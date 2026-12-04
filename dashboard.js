// MPS 생산계획 대시보드 - 화면 로직 (dashboard.html 에서 분리)
        // ========== Theme Management ==========
        function initTheme() {
            const savedTheme = localStorage.getItem('mps_theme') || 'dark';
            document.documentElement.setAttribute('data-theme', savedTheme);
        }
        initTheme();

        function toggleTheme() {
            const currentTheme = document.documentElement.getAttribute('data-theme') || 'dark';
            const newTheme = currentTheme === 'dark' ? 'light' : 'dark';
            document.documentElement.setAttribute('data-theme', newTheme);
            localStorage.setItem('mps_theme', newTheme);
            updateThemeButton(newTheme);
        }

        function updateThemeButton(theme) {
            const btn = document.getElementById('theme-toggle-btn');
            if (btn) {
                if (theme === 'light') {
                    btn.innerHTML = '🌙 다크 모드';
                } else {
                    btn.innerHTML = '☀️ 라이트 모드';
                }
            }
        }

        // ========== Chronological Month Sorting Utility (Rolling Plan Year-Wrap Aware) ==========
        function getChronologicalMonthSorter(monthsArray) {
            const getMonthNum = (m) => parseInt(String(m).replace(/[^0-9]/g, '')) || 0;
            const numList = Array.from(new Set((monthsArray || []).map(getMonthNum))).filter(n => n >= 1 && n <= 12);
            numList.sort((a, b) => a - b);

            let maxGap = 0;
            let splitAfter = -1;
            for (let i = 0; i < numList.length - 1; i++) {
                const gap = numList[i + 1] - numList[i];
                if (gap > maxGap) {
                    maxGap = gap;
                    splitAfter = numList[i];
                }
            }

            const hasWrap = maxGap > 3; // In a 6-month rolling window, gap > 3 indicates year-end wrap (e.g. between 1 and 8)

            const getChronoVal = (m) => {
                const n = getMonthNum(m);
                if (hasWrap && n <= splitAfter) {
                    return n + 12; // Next year months (e.g. 1월 -> 13)
                }
                return n;
            };

            return {
                getChronoVal,
                sort: (arr) => [...arr].sort((a, b) => getChronoVal(a) - getChronoVal(b))
            };
        }

        function sortMonthsChronologically(monthsArray) {
            const sorter = getChronologicalMonthSorter(monthsArray);
            return sorter.sort(monthsArray);
        }

        let queryLoadingHideTimer = null;
        let queryLoadingSafetyTimer = null;

        function showQueryLoading(msg = '데이터 조회 및 분석 중...') {
            if (queryLoadingHideTimer) {
                clearTimeout(queryLoadingHideTimer);
                queryLoadingHideTimer = null;
            }
            if (queryLoadingSafetyTimer) {
                clearTimeout(queryLoadingSafetyTimer);
                queryLoadingSafetyTimer = null;
            }

            const indicator = document.getElementById('query-loading-indicator');
            const textEl = document.getElementById('query-loading-text');
            if (indicator && textEl) {
                textEl.textContent = msg;
                indicator.style.display = 'inline-flex';
                requestAnimationFrame(() => {
                    indicator.style.opacity = '1';
                });
            }

            // Safety timeout: automatically force-hide after 3.5s to prevent any stuck state
            queryLoadingSafetyTimer = setTimeout(() => {
                hideQueryLoading(true);
            }, 3500);
        }

        function hideQueryLoading(force = false) {
            if (queryLoadingSafetyTimer) {
                clearTimeout(queryLoadingSafetyTimer);
                queryLoadingSafetyTimer = null;
            }
            if (queryLoadingHideTimer) {
                clearTimeout(queryLoadingHideTimer);
                queryLoadingHideTimer = null;
            }

            const indicator = document.getElementById('query-loading-indicator');
            if (!indicator) return;

            if (force) {
                indicator.style.opacity = '0';
                indicator.style.display = 'none';
                return;
            }

            indicator.style.opacity = '0';
            queryLoadingHideTimer = setTimeout(() => {
                indicator.style.display = 'none';
            }, 220);
        }

        function runWithLoading(workFn, msg = '데이터 조회 중...') {
            showQueryLoading(msg);
            requestAnimationFrame(() => {
                setTimeout(() => {
                    try {
                        workFn();
                    } catch (err) {
                        console.error('runWithLoading error:', err);
                    } finally {
                        hideQueryLoading();
                    }
                }, 16);
            });
        }

        const extractBtn = document.getElementById('extract-btn');
        const statusMsg = document.getElementById('status-msg');
        const processingText = document.getElementById('processing-text');
        const controls = document.getElementById('controls');
        const tableContainer = document.getElementById('table-container');
        const tableHead = document.getElementById('table-head');
        const tableBody = document.getElementById('table-body');
        const loader = document.getElementById('loader');
        const stats = document.getElementById('stats');
        const totalRowsSpan = document.getElementById('total-rows');

        const searchModel = document.getElementById('search-model');

        let activeFilters = {
            sites: [],
            selectedSites: [],
            groups: [],
            selectedGroups: [],
            models: [],
            selectedModels: [],
            months: [],
            selectedMonths: [],
            divisions: ['TC', 'MC'],
            selectedDivisions: ['TC', 'MC'],
            shifts: ['1직', '2직', '3직', '4직', '5직'],
            selectedShifts: ['1직', '2직', '3직', '4직', '5직']
        };

        function getDivision(groupName) {
            if (!groupName) return '기타';
            const match = groupName.trim().match(/^(\d+)/);
            if (!match) {
                const upper = groupName.toUpperCase();
                if (upper.includes('MC') || upper.includes('DNM') || upper.includes('MYNX') || upper.includes('VM') || upper.includes('DVF') || upper.includes('VCF')) {
                    return 'MC';
                }
                if (upper.includes('LYNX') || upper.includes('PUMA') || upper.includes('SMX') || upper.includes('GT') || upper.includes('DNT')) {
                    return 'TC';
                }
                return '기타';
            }
            const num = parseInt(match[1]);
            if ((num >= 1 && num <= 17) || num === 34) {
                return 'MC';
            } else if ((num >= 18 && num <= 33) || num === 38 || num === 90) {
                return 'TC';
            }
            return '기타';
        }

        function isNamsanSite(siteStr, lineName = '') {
            const s = (siteStr || '').toString().trim();
            const l = (lineName || '').toString().trim();
            if (s.includes('OEM') || s.includes('외주') || l.includes('OEM') || l.includes('외주')) return false;
            if (s === '남산' || s.includes('남산') || s === '1840' || s === '1841' ||
                s.startsWith('MC') || s.startsWith('TC') || s.startsWith('0AM') || s.startsWith('0AT')) return true;
            if (l && (l.includes('남산') || l.startsWith('MC') || l.startsWith('TC') || l.startsWith('0AM') || l.startsWith('0AT'))) return true;
            return false;
        }

        function isSiteMatch(rowSite, selectedSites, allSites) {
            if (!rowSite) return selectedSites.length === allSites.length;
            if (selectedSites.includes(rowSite)) return true;
            const normRow = (rowSite || '').toString().trim();
            const isOemOrOutsource = normRow.includes('OEM') || normRow.includes('외주');
            return selectedSites.some(sel => {
                const normSel = (sel || '').toString().trim();
                if (normSel === normRow) return true;
                // OEM 또는 외주 생산처(예: 쎈텍_OEM_1840, 세양_공정외주_1840 등)는 '남산'/'성주' 선택 시 절대 섞이지 않도록 분리
                if (isOemOrOutsource) return false;
                if ((normSel.includes('남산') || normSel === '남산') && 
                    (normRow.includes('남산') || normRow === '1840' || normRow === '1841' || normRow.startsWith('MC') || normRow.startsWith('TC') || normRow.startsWith('0AM') || normRow.startsWith('0AT'))) return true;
                if ((normSel.includes('성주') || normSel === '성주') && 
                    (normRow.includes('성주') || normRow === '1842')) return true;
                return false;
            });
        }

        function getShift(row) {
            if (!row) return '미지정';
            if (row.Shift) return row.Shift;

            if (!manualSiteMap || Object.keys(manualSiteMap).length === 0) {
                parseSiteMaster();
            }

            let mappedSite = '';
            const verCode = (row.Ver || row.LineCode || row.Code || '').toString().trim().toUpperCase();
            if (verCode) {
                for (const [prefix, siteName] of Object.entries(manualSiteMap)) {
                    if (prefix && verCode.startsWith(prefix.trim().toUpperCase())) {
                        mappedSite = siteName;
                        break;
                    }
                }
            }

            const str = [
                row.Code || '',
                row.LineCode || '',
                row.LineName || '',
                row.Ver || '',
                row.RawSite || '',
                row.Site || '',
                row.SiteName || '',
                row['Site'] || '',
                row.Product || '',
                row.ProductName || '',
                mappedSite
            ].join(' ').toUpperCase();

            // MC 1~4직 & TC 1~5직 라인코드 및 텍스트 체크
            if (/0AM1|0AMA|0AMB|0AT1|0ATA|0ATH/.test(str) || str.includes('1직')) return '1직';
            if (/0AM2|0AT2|0ATB|0ATI/.test(str) || str.includes('2직')) return '2직';
            if (/0AM3|0AMC|0AT3|0ATC|0ATJ/.test(str) || str.includes('3직')) return '3직';
            if (/0AM4|0AMD|0AT4|0ATD|0ATK/.test(str) || str.includes('4직')) return '4직';
            if (/0AM5|0AME|0AT5|0ATE|0ATL|0ATS/.test(str) || str.includes('5직')) return '5직';

            return '미지정';
        }

        let lastSelectedSites = [];
        let lastSelectedDivisions = ['TC', 'MC'];
        let lastSelectedGroups = [];

        const tabSystem = document.getElementById('tab-system');
        const actionArea = document.getElementById('action-area');
        const checkUnmapped = document.getElementById('check-unmapped');
        const tabMain = document.getElementById('tab-main');
        const tabSummary = document.getElementById('tab-summary');

        let rawData = [];
        let unusedData = [];
        let originalRawData = [];
        let originalUnusedData = [];
        let filteredData = [];
        let selectedMainRow = null;

        // 매칭 결과 표에서 선택한 호기 (클릭으로 선택 → Enter로 상세 팝업)
        function selectMainRow(row, trEl = null) {
            selectedMainRow = row;
            document.querySelectorAll('#table-body tr.row-selected').forEach(t => t.classList.remove('row-selected'));
            if (trEl) trEl.classList.add('row-selected');
        }

        function markSelectedTr(trEl) {
            if (!trEl || !trEl.parentElement) return;
            trEl.parentElement.querySelectorAll('tr.row-selected').forEach(t => t.classList.remove('row-selected'));
            trEl.classList.add('row-selected');
        }

        function isAnyModalOpen() {
            return [...document.querySelectorAll('[id$="-overlay"], .modal-overlay, .app-modal-overlay')]
                .some(el => el.getClientRects().length > 0 && getComputedStyle(el).display !== 'none' && getComputedStyle(el).visibility !== 'hidden');
        }

        document.addEventListener('keydown', (e) => {
            if (e.isComposing) return;
            // ESC: 가장 위에 열린 팝업 닫기 (공용 안내창 → 호기 상세 팝업 순)
            if (e.key === 'Escape') {
                if (document.getElementById('app-modal-overlay')) { e.preventDefault(); closeAppModal(); return; }
                const detail = document.getElementById('item-detail-overlay');
                if (detail && getComputedStyle(detail).display !== 'none') { e.preventDefault(); closeItemDetail(); return; }
                return;
            }
            if (e.key !== 'Enter') return;
            const tag = (document.activeElement && document.activeElement.tagName) || '';
            if (['INPUT', 'TEXTAREA', 'SELECT', 'BUTTON'].includes(tag)) return;
            if ((currentTab !== 'main' && currentTab !== 'component') || isAnyModalOpen()) return;
            const tbodyId = currentTab === 'main' ? 'table-body' : 'component-body';
            // 방향키·클릭으로 선택된 셀이 있으면 그 행 기준, 없으면 선택 표시된 행
            const cell = document.querySelector(`#${tbodyId} td.selected-cell`);
            const trEl = cell ? cell.closest('tr') : document.querySelector(`#${tbodyId} tr.row-selected`);
            const row = (trEl && trEl._row) || (currentTab === 'main' ? selectedMainRow : null);
            if (!row) return;
            e.preventDefault();
            if (currentTab === 'main' && trEl && trEl._row) selectMainRow(trEl._row, trEl);
            showItemDetail(row);
        });
        let headers = [];
        let currentTab = 'main';
        let currentSortKey = null;
        let currentSortDirection = null;

        const allHeaders = ['Month', 'Site', 'Group', 'Model', 'RPM', 'Code', 'Product', 'Qty', 'Serial', 'OrderNum', 'SalesDoc', 'StartDate', 'Customer'];
        const headerLabels = {
            'Month':'월', 'Site':'생산처', 'Group':'기종분류', 'Model':'기종', 'RPM':'RPM', 'Code':'모델코드', 
            'Product':'품명', 'Qty':'수량', 'Serial':'S/O 시리얼', 'OrderNum':'주문번호', 
            'SalesDoc':'Sales Doc', 'StartDate':'시작일', 'Customer':'고객명 (출하처)'
        };
        let userVisibleHeaders = [...allHeaders];

        // 개인화 열 설정 및 서버 공유 사이트 마스터 로드
        async function loadUserPreferences(retryCount = 0) {
            try {
                const response = await fetch('/api/preferences');
                if (!response.ok) throw new Error('API 오류');
                const data = await response.json();
                if (data.success && data.preferences) {
                    if (Array.isArray(data.preferences.visibleHeaders)) {
                        userVisibleHeaders = data.preferences.visibleHeaders.filter(h => allHeaders.includes(h));
                        renderTable();
                    }
                    // 서버에 저장된 공통 사이트 마스터가 있으면 모든 팀원 PC에 동일하게 동기화 적용
                    if (typeof data.preferences.siteMasterText === 'string' && data.preferences.siteMasterText.trim()) {
                        const prevSite = localStorage.getItem('mps_site_master');
                        const serverSite = data.preferences.siteMasterText;
                        const serverRule = data.preferences.ruleMasterText || DEFAULT_RULES;
                        localStorage.setItem('mps_site_master', serverSite);
                        localStorage.setItem('mps_rule_master', serverRule);
                        if (siteMasterText) siteMasterText.value = serverSite;
                        if (ruleMasterText) ruleMasterText.value = serverRule;
                        parseSiteMaster();
                        // 만약 기존 로컬 사이트 마스터와 달랐고 이미 데이터가 로드된 상태라면 재추출
                        if (prevSite !== serverSite && (selectedSavedFile || selectedXlsxFile) && originalRawData.length > 0) {
                            startExtraction();
                        }
                    } else {
                        // 서버에 아직 사이트 마스터가 없고 관리자 브라우저에 커스텀 마스터가 있다면 서버로 자동 백업/공유
                        const localCustomSite = localStorage.getItem('mps_site_master');
                        const localCustomRule = localStorage.getItem('mps_rule_master');
                        if (localCustomSite && currentAuth && currentAuth.isAdmin) {
                            fetch('/api/preferences', {
                                method: 'POST',
                                headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                                body: JSON.stringify({
                                    siteMasterText: localCustomSite,
                                    ruleMasterText: localCustomRule || DEFAULT_RULES
                                })
                            }).catch(() => {});
                        }
                    }
                }
            } catch (err) {
                console.warn(`Failed to load user preferences (Attempt ${retryCount + 1}):`, err.message);
                if (retryCount < 4) {
                    setTimeout(() => loadUserPreferences(retryCount + 1), 800);
                    return;
                }
            }
            renderColumnSettingsDropdown();
        }

        // 개인화 열 설정 저장
        async function saveUserPreferences() {
            try {
                await fetch('/api/preferences', {
                    method: 'POST',
                    headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                    body: JSON.stringify({ visibleHeaders: userVisibleHeaders })
                });
            } catch (err) {
                console.error('Failed to save user preferences:', err);
            }
        }

        // 열 설정 모달 토글
        function toggleColumnSettings() {
            const dropdown = document.getElementById('col-settings-dropdown');
            if (dropdown) {
                dropdown.classList.toggle('active');
            }
        }

        // 초기화
        async function resetColumns() {
            userVisibleHeaders = [...allHeaders];
            await saveUserPreferences();
            renderColumnSettingsDropdown();
            renderTable();
        }

        // 열 체크박스 리스트 렌더링
        function renderColumnSettingsDropdown() {
            const container = document.getElementById('col-options-list');
            if (!container) return;
            container.innerHTML = '';
            
            allHeaders.forEach(h => {
                const label = document.createElement('label');
                label.className = 'column-settings-option';
                
                const checkbox = document.createElement('input');
                checkbox.type = 'checkbox';
                checkbox.checked = userVisibleHeaders.includes(h);
                
                checkbox.onchange = async () => {
                    if (checkbox.checked) {
                        if (!userVisibleHeaders.includes(h)) {
                            userVisibleHeaders.push(h);
                            userVisibleHeaders.sort((a, b) => allHeaders.indexOf(a) - allHeaders.indexOf(b));
                        }
                    } else {
                        if (userVisibleHeaders.length <= 1) {
                            alert('최소 한 개 이상의 열은 선택해야 합니다.');
                            checkbox.checked = true;
                            return;
                        }
                        userVisibleHeaders = userVisibleHeaders.filter(col => col !== h);
                    }
                    await saveUserPreferences();
                    renderTable();
                };
                
                label.appendChild(checkbox);
                label.appendChild(document.createTextNode(` ${headerLabels[h]}`));
                container.appendChild(label);
            });
        }

        // 드롭다운 외부 클릭 시 닫기
        document.addEventListener('click', (e) => {
            const container = document.querySelector('.column-settings-container');
            const dropdown = document.getElementById('col-settings-dropdown');
            if (container && dropdown && !container.contains(e.target)) {
                dropdown.classList.remove('active');
            }
        });

        function getCellValue(row, h) {
            let val = row[h] || '';
            if (row.isUnmapped) {
                if (h === 'Model') val = row['UnmappedModel'] || row['Model'] || '';
                if (h === 'Product') val = row['ProductName'] || '';
                if (h === 'Code') val = row['ModelCode'] || '';
            }
            return val.toString().trim();
        }
        window.masterPlan = null;
        window.masterModels = null;

        const DEFAULT_SITE_MASTER = `0AM1: MC1직_조립_1840
0AM2: MC2직_조립_1840
0AM3: MC3직_조립_1840
0AM4: MC4직_조립_1840
0AM5: MC5직_조립_1840
0AMA: MC1직_조립_1840 (대영코어텍)
0AMB: MC1직_조립_1840 (삼익테크)
0AMC: MC3직_조립_1840 (BASE 선후)
0AMD: MC4직_조립_1840 (BASE 선후)
0AME: MC5직_조립_1840 (Base대청정밀)
0ARD: 남산 시제작실_PM
0ASY: 세양_공정외주_1840
0AT1: TC1직_조립_1840
0AT2: TC2직_조립_1840
0AT3: TC3직_조립_1840
0AT4: TC4직_조립_1840
0AT5: TC5직_조립_1840
0AT6: TC6직_조립_1840
0ATA: TC1직_조립_1840(1Base)
0ATB: TC2직_조립_1840(1Base)
0ATC: TC3직_조립_1840(1Base)
0ATD: TC4직_조립_1840(1Base)
0ATE: TC5직_조립_1840(1Base)
0ATF: TC6직_조립_1840(1Base)
0ATH: TC1직_조립_1840(2Base)
0ATI: TC2직_조립_1840(2Base)
0ATJ: TC3직_조립_1840(2Base)
0ATK: TC4직_조립_1840(2Base)
0ATL: TC5직_조립_1840(2Base)
0ATM: TC6직_조립_1840(2Base)
0ATS: TC5직_조립_1840(3Base)
0ATU: TC6직_조립_1840(1Base)
0AYA: 연암_공정외주_1840
9ACE: 지티테크
9ACT: 쎈텍_OEM_1840
9ADG: 대건테크_OEM_1840
9ADS: 동서_OEM_1840
9ADY: 11. 대영
9AHK: 한국공작기계_OEM_1840
9AHN: 20. 헤넥스
9AHT: 21. 휴텍
9AJL: 05. 정일
9AKB: 금동BOR_OEM_1840
9AKH: 기흥기계_OEM_1840
9AKM: 금동MC_OEM_1840
9AKT: 금동TC_OEM_1840
9ANS: 21. 남선
9ASJ: 09. 서진
9ASK: 07. 삼광
9ASN: 15. 신우
9AST: 05. 세양
9ASW: 04. 성우
9ASY: 05. 세양
9ATS: 17. 텍슨
9AUI: 유지인트_OEM_1840
9AWJ: 06. 원진
9AYA: 19. LEO
PHAN: DLX 450D
DST: 22. 지티테크`;

        // 사이트 마스터 수동 맵
        let manualSiteMap = {};
        const siteMasterText = document.getElementById('site-master-text');
        const ruleMasterText = document.getElementById('rule-master-text');

        const DEFAULT_RULES = `[NHP6300 II 규칙]
- 로마자 II가 기종명에 포함된 경우, 품명의 첫 번째 '-' 앞에 자동으로 II를 고려하여 매칭합니다. (데이터 원본은 유지)`;

        // 사이트 마스터 로드
        function loadSiteMaster() {
            let savedSite = localStorage.getItem('mps_site_master');
            let savedRule = localStorage.getItem('mps_rule_master');
            
            if (!savedSite) savedSite = DEFAULT_SITE_MASTER;
            if (!savedRule) savedRule = DEFAULT_RULES;

            siteMasterText.value = savedSite;
            ruleMasterText.value = savedRule;
            parseSiteMaster();
        }

        function parseSiteMaster() {
            const rawText = (siteMasterText && siteMasterText.value) ? siteMasterText.value : (localStorage.getItem('mps_site_master') || DEFAULT_SITE_MASTER);
            const lines = rawText.split('\n');
            const newMap = {};
            lines.forEach(line => {
                const parts = line.split(':');
                if (parts.length >= 2) {
                    const ver = parts[0].trim();
                    const site = parts.slice(1).join(':').trim();
                    if (ver && site) newMap[ver] = site;
                }
            });
            manualSiteMap = newMap;
            console.log('Manual Site Map loaded:', manualSiteMap);
        }

        // 페이지 로드 즉시 기본 사이트 마스터 파싱 수행
        parseSiteMaster();

        async function saveSiteMaster() {
            localStorage.setItem('mps_site_master', siteMasterText.value);
            localStorage.setItem('mps_rule_master', ruleMasterText.value);
            parseSiteMaster();
            if (currentAuth && currentAuth.isAdmin) {
                try {
                    await fetch('/api/preferences', {
                        method: 'POST',
                        headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                        body: JSON.stringify({
                            siteMasterText: siteMasterText.value,
                            ruleMasterText: ruleMasterText.value
                        })
                    });
                } catch (e) {
                    console.warn('서버 사이트 마스터 동기화 저장 실패:', e);
                }
            }
            alert('사이트 마스터 및 매핑 규칙이 서버에 저장되어 모든 사용자에게 동일하게 반영됩니다.');
            location.reload();
        }

        async function resetSiteMaster() {
            if (confirm('⚠️ 모든 수동 매핑 규칙(사이트 마스터)을 초기화하시겠습니까?\n저장된 커스텀 명칭들이 모두 삭제되고 기본 사이트 마스터로 복구됩니다.')) {
                localStorage.removeItem('mps_site_master');
                localStorage.removeItem('mps_rule_master');
                if (currentAuth && currentAuth.isAdmin) {
                    try {
                        await fetch('/api/preferences', {
                            method: 'POST',
                            headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                            body: JSON.stringify({
                                siteMasterText: DEFAULT_SITE_MASTER,
                                ruleMasterText: DEFAULT_RULES
                            })
                        });
                    } catch (e) {}
                }
                alert('모든 규칙이 초기화되었습니다. 페이지를 새로고침합니다.');
                location.reload();
            }
        }

        // ========== Client-side Excel processing (SheetJS) ==========
        let selectedXlsxFile = null;
        let selectedSavedFile = null;
        let savedMpsFiles = [];

        async function fetchSavedMpsFiles(retryCount = 0) {
            const listContainer = document.getElementById('saved-files-list');
            if (!listContainer) return;
            if (retryCount === 0) {
                listContainer.innerHTML = '<div style="color: var(--text-secondary); text-align: center; margin-top: 3rem; font-size: 0.9rem;">불러오는 중...</div>';
            }
            
            try {
                const response = await fetch('/api/list-files');
                if (!response.ok) throw new Error('파일 목록 조회 실패');
                const data = await response.json();
                
                if (data.success && data.files) {
                    savedMpsFiles = data.files;
                    renderSavedFilesList();
                    populateCompareSelects();
                } else {
                    listContainer.innerHTML = '<div style="color: var(--danger); text-align: center; margin-top: 3rem; font-size: 0.9rem;">불러오기 실패</div>';
                }
            } catch (e) {
                console.warn(`[fetchSavedMpsFiles] Attempt ${retryCount + 1} failed. Retrying...`, e);
                if (retryCount < 4) { // 최대 5번 재시도 (800ms 간격)
                    setTimeout(() => {
                        fetchSavedMpsFiles(retryCount + 1);
                    }, 800);
                } else {
                    listContainer.innerHTML = '<div style="color: var(--danger); text-align: center; margin-top: 3rem; font-size: 0.9rem;">오류 발생</div>';
                }
            }
        }

        function renderSavedFilesList() {
            renderViewerPlanSelect();
            const listContainer = document.getElementById('saved-files-list');
            if (!listContainer) return;
            listContainer.innerHTML = '';
            
            if (savedMpsFiles.length === 0) {
                listContainer.innerHTML = '<div style="color: var(--text-secondary); text-align: center; margin-top: 3.5rem; font-size: 0.9rem; text-align: center;">저장된 파일 없음</div>';
                return;
            }
            
            const lastSavedFile = localStorage.getItem('lastMpsFilename');
            
            savedMpsFiles.forEach(file => {
                const item = document.createElement('div');
                const isSelected = selectedSavedFile === file.filename;
                item.className = 'saved-file-item' + (isSelected ? ' selected' : '');
                
                const sizeStr = file.size ? `${(file.size / 1024).toFixed(0)} KB` : '크기 불명';
                
                let dateStr = '';
                if (file.mtime) {
                    const d = new Date(file.mtime);
                    dateStr = `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')} ${String(d.getHours()).padStart(2,'0')}:${String(d.getMinutes()).padStart(2,'0')}`;
                }
                
                item.onclick = () => selectSavedFile(file.filename);
                
                const infoDiv = document.createElement('div');
                infoDiv.style.flex = '1';
                infoDiv.style.minWidth = '0';
                infoDiv.innerHTML = `
                    <div style="font-weight:600; color:${isSelected ? 'var(--accent-color)' : 'var(--text-primary)'}; font-size:0.9rem; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;">📄 ${file.filename}</div>
                    <div style="font-size:0.75rem; color:var(--text-secondary); margin-top:0.2rem;">${sizeStr} | ${dateStr}</div>
                `;
                
                const rightDiv = document.createElement('div');
                rightDiv.style.display = 'flex';
                rightDiv.style.alignItems = 'center';
                rightDiv.style.gap = '0.35rem';
                rightDiv.style.flexShrink = '0';

                if (file.filename === lastSavedFile) {
                    const badge = document.createElement('div');
                    badge.textContent = '최근 분석됨';
                    badge.style.fontSize = '0.7rem';
                    badge.style.background = 'rgba(16,185,129,0.15)';
                    badge.style.color = '#10b981';
                    badge.style.border = '1px solid rgba(16,185,129,0.3)';
                    badge.style.padding = '0.1rem 0.3rem';
                    badge.style.borderRadius = '4px';
                    rightDiv.appendChild(badge);
                }

                if (currentAuth.isAdmin) {
                    const delBtn = document.createElement('button');
                    delBtn.className = 'btn-file-delete';
                    delBtn.innerHTML = '🗑️';
                    delBtn.title = `${file.filename} 서버에서 영구 삭제`;
                    delBtn.style.background = 'rgba(239, 68, 68, 0.12)';
                    delBtn.style.border = '1px solid rgba(239, 68, 68, 0.3)';
                    delBtn.style.color = '#ef4444';
                    delBtn.style.padding = '2px 6px';
                    delBtn.style.borderRadius = '5px';
                    delBtn.style.fontSize = '0.8rem';
                    delBtn.style.cursor = 'pointer';
                    delBtn.style.lineHeight = '1';
                    delBtn.style.transition = 'all 0.15s ease';
                    delBtn.onmouseover = () => {
                        delBtn.style.background = 'rgba(239, 68, 68, 0.25)';
                        delBtn.style.borderColor = '#ef4444';
                    };
                    delBtn.onmouseout = () => {
                        delBtn.style.background = 'rgba(239, 68, 68, 0.12)';
                        delBtn.style.borderColor = 'rgba(239, 68, 68, 0.3)';
                    };
                    delBtn.onclick = (e) => deleteSavedMpsFile(file.filename, e);
                    rightDiv.appendChild(delBtn);
                }
                
                item.appendChild(infoDiv);
                item.appendChild(rightDiv);
                
                listContainer.appendChild(item);
            });
        }

        async function deleteSavedMpsFile(filename, e) {
            if (e) e.stopPropagation();
            if (!currentAuth.isAdmin) {
                alert('파일 삭제는 관리자만 가능합니다.');
                return;
            }
            if (!confirm(`정말로 서버에서 "${filename}" 파일을 영구 삭제하시겠습니까?\n\n(삭제 후 복구할 수 없습니다)`)) {
                return;
            }

            try {
                showQueryLoading(`"${filename}" 파일 삭제 중...`);
                const res = await fetch('/api/delete-file', {
                    method: 'POST',
                    headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                    body: JSON.stringify({ filename })
                });
                const data = await res.json();
                if (data.success) {
                    alert(`"${filename}" 파일이 서버에서 삭제되었습니다.`);
                    if (selectedSavedFile === filename) {
                        selectedSavedFile = null;
                        const fnDisplay = document.getElementById('file-name-display');
                        if (fnDisplay) {
                            fnDisplay.textContent = '클릭하여 .xlsx 파일을 선택하세요';
                            fnDisplay.style.color = 'var(--accent-color)';
                        }
                        const dropZone = document.getElementById('drop-zone');
                        if (dropZone) {
                            dropZone.style.background = 'rgba(255,255,255,0.02)';
                            dropZone.style.borderColor = 'var(--border-color)';
                        }
                        extractBtn.disabled = true;
                        extractBtn.style.opacity = '0.5';
                    }
                    await fetchSavedMpsFiles();
                } else {
                    alert('파일 삭제 실패: ' + (data.error || '알 수 없는 오류'));
                }
            } catch (err) {
                alert('파일 삭제 중 오류가 발생했습니다: ' + err.message);
            } finally {
                hideQueryLoading();
            }
        }

        function selectSavedFile(filename) {
            selectedSavedFile = filename;
            selectedXlsxFile = null;
            
            document.getElementById('file-name-display').textContent = `💾 서버 저장 파일: ${filename}`;
            setViewerInfo({ mpsFile: filename.replace(/\.xlsx$/i, '') });
            document.getElementById('file-name-display').style.color = '#10b981';
            
            const dropZone = document.getElementById('drop-zone');
            dropZone.style.background = 'rgba(16,185,129,0.03)';
            dropZone.style.borderColor = '#10b981';
            
            extractBtn.disabled = false;
            extractBtn.style.opacity = '1';
            const span = extractBtn.querySelector('span');
            if (span) span.textContent = '🚀 선택된 파일 분석 시작';
            
            renderSavedFilesList();
        }

        // ==========================================
        // SAP ERP One-Stop Auto Sync Logic
        // ==========================================
        let sapSyncPollingInterval = null;
        let lastKnownSapMtimes = null;
        let lastHandledSyncFinishedAt = null;
        let wasSyncRunning = false;

        // 동기화 중단 버튼 표시 (관리자 PC에서만 의미 있음 - 권한 없으면 서버가 거절)
        function setSapCancelButtons(running, requested = false) {
            ['sap-sync-cancel-btn', 'header-sap-cancel-btn'].forEach(id => {
                const b = document.getElementById(id);
                if (!b) return;
                b.style.display = running ? 'flex' : 'none';
                b.disabled = !!requested;
                b.style.opacity = requested ? '0.6' : '1';
                b.textContent = requested ? '⏳ 중단 중...' : (id === 'header-sap-cancel-btn' ? '⏹ 중단' : '⏹ 동기화 중단');
            });
        }

        async function cancelSapSync() {
            if (!confirm('진행 중인 SAP 동기화를 중단할까요?\n\n- 실행 중인 SAP 조회를 멈추고 동기화용 SAP 세션을 닫습니다.\n- 지금까지 수집한 결과는 버리고, 기존 데이터를 그대로 유지합니다.')) return;
            setSapCancelButtons(true, true);
            try {
                const res = await fetch('/api/sync-sap/cancel', { method: 'POST', headers: getAdminHeaders({ 'Content-Type': 'application/json' }) });
                const data = await res.json();
                if (!res.ok || !data.success) {
                    setSapCancelButtons(true, false);
                    alert('중단 요청 실패: ' + (data.error || data.message || '권한 없음'));
                    return;
                }
                if (typeof showToast === 'function') showToast('⏹ ' + data.message);
                fetchSapSyncStatus();
            } catch (e) {
                setSapCancelButtons(true, false);
                alert('서버 연결 실패: ' + e.message);
            }
        }

        async function fetchSapSyncStatus() {
            try {
                const res = await fetch('/api/sync-sap/status');
                if (!res.ok) return;
                const data = await res.json();
                if (!data.success) return;

                // 4개 SAP 파일 최신 수정 시간 감지 (사내망 열려있는 모든 동료 PC 화면에 실시간 자동 결합)
                if (data.files) {
                    const currentMtimes = Object.keys(data.files).sort().map(k => `${k}:${data.files[k]?.mtime || ''}`).join('|');
                    if (lastKnownSapMtimes !== null && currentMtimes !== lastKnownSapMtimes && !data.running) {
                        console.log('[SAP Sync] Server SAP files updated! Automatically reloading latest component data for all viewers...');
                        lastKnownSapMtimes = currentMtimes;
                        if (typeof loadSavedSapFiles === 'function') {
                            loadSavedSapFiles();
                            if (typeof showToast === 'function') {
                                showToast('✨ 최신 SAP 가공품 소요 데이터가 실시간으로 자동 갱신되었습니다.');
                            }
                        }
                    } else if (lastKnownSapMtimes === null) {
                        lastKnownSapMtimes = currentMtimes;
                    }

                    const fmtDate = (mtime) => {
                        if (!mtime) return '파일 없음';
                        const d = new Date(mtime);
                        return `${d.getMonth()+1}/${d.getDate()} ${String(d.getHours()).padStart(2,'0')}:${String(d.getMinutes()).padStart(2,'0')}`;
                    };
                    const el1840 = document.getElementById('sap-status-1840');
                    const elComp1840 = document.getElementById('sap-status-comp-1840');
                    const el1842 = document.getElementById('sap-status-1842');
                    const elComp1842 = document.getElementById('sap-status-comp-1842');

                    const fmtFileText = (f) => {
                        if (!f) return '미수집';
                        const rowsText = f.rows ? ` · ${Number(f.rows).toLocaleString()}건` : '';
                        return `${fmtDate(f.mtime)} (${f.size}${rowsText})`;
                    };
                    if (el1840) el1840.innerText = fmtFileText(data.files['sap_1840.mhtml']);
                    if (elComp1840) elComp1840.innerText = fmtFileText(data.files['sap_component_1840.mhtml']);
                    if (el1842) el1842.innerText = fmtFileText(data.files['sap_1842.mhtml']);
                    if (elComp1842) elComp1842.innerText = fmtFileText(data.files['sap_component_1842.mhtml']);
                }

                const badge = document.getElementById('sap-sync-badge');
                const progressBox = document.getElementById('sap-sync-progress-box');
                const progressBar = document.getElementById('sap-sync-progress-bar');
                const liveText = document.getElementById('sap-sync-live-text');
                const pctEl = document.getElementById('sap-sync-pct');
                const completedInfoEl = document.getElementById('sap-sync-completed-info');
                const completedTimeEl = document.getElementById('sap-sync-completed-time');
                const elapsedTimeEl = document.getElementById('sap-sync-elapsed-time');
                const syncBtn = document.getElementById('sap-sync-btn');
                const headerBtn = document.getElementById('header-sap-sync-btn');

                const fmtFullTimestamp = (isoOrMs) => {
                    if (!isoOrMs) return '';
                    const d = new Date(isoOrMs);
                    if (isNaN(d.getTime())) return '';
                    const yyyy = d.getFullYear();
                    const mm = String(d.getMonth() + 1).padStart(2, '0');
                    const dd = String(d.getDate()).padStart(2, '0');
                    const hh = String(d.getHours()).padStart(2, '0');
                    const mi = String(d.getMinutes()).padStart(2, '0');
                    const ss = String(d.getSeconds()).padStart(2, '0');
                    return `${yyyy}-${mm}-${dd} ${hh}:${mi}:${ss}`;
                };

                const fmtDuration = (startIso, endIso) => {
                    if (!startIso || !endIso) return '';
                    const diffSec = Math.max(0, Math.round((new Date(endIso).getTime() - new Date(startIso).getTime()) / 1000));
                    if (!diffSec || isNaN(diffSec)) return '';
                    const mins = Math.floor(diffSec / 60);
                    const secs = diffSec % 60;
                    return mins > 0 ? `${mins}분 ${secs}초` : `${secs}초`;
                };

                // Fallback finishedAt/startedAt from data.files if server hasn't populated finishedAt yet
                let effectiveFinishedAt = data.finishedAt || null;
                let effectiveStartedAt = data.startedAt || null;
                if (!effectiveFinishedAt && data.files) {
                    let maxMs = 0;
                    let minMs = Infinity;
                    Object.values(data.files).forEach(f => {
                        const ms = f && (f.mtimeMs || (f.mtime ? new Date(f.mtime).getTime() : 0));
                        if (ms) {
                            if (ms > maxMs) maxMs = ms;
                            if (ms < minMs) minMs = ms;
                        }
                    });
                    if (maxMs > 0) {
                        effectiveFinishedAt = new Date(maxMs).toISOString();
                        if (!effectiveStartedAt && minMs < maxMs && (maxMs - minMs) < 6 * 3600 * 1000) {
                            effectiveStartedAt = new Date(minMs).toISOString();
                        }
                    }
                }

                if (effectiveFinishedAt) setViewerInfo({ syncAt: effectiveFinishedAt });

                const resetCardHighlights = () => {
                    ['sap-card-1840', 'sap-card-comp-1840', 'sap-card-1842', 'sap-card-comp-1842'].forEach(id => {
                        const card = document.getElementById(id);
                        if (card) {
                            card.style.borderColor = 'rgba(255,255,255,0.08)';
                            card.style.background = 'rgba(15, 23, 42, 0.65)';
                        }
                    });
                };

                if (data.running) {
                    wasSyncRunning = true;
                    const step = data.currentStep || 1;
                    const total = data.totalSteps || 4;
                    const pct = typeof data.progressPct === 'number'
                        ? Math.max(0, Math.min(99, Math.round(data.progressPct)))
                        : Math.min(100, Math.round((step / total) * 100));

                    if (badge) {
                        badge.style.background = 'rgba(234, 179, 8, 0.2)';
                        badge.style.color = '#facc15';
                        badge.innerText = `진행 중 [${step}/${total}단계] (${pct}%)`;
                    }
                    if (progressBox) progressBox.style.display = 'block';
                    if (progressBar) progressBar.style.width = `${pct}%`;
                    if (pctEl) pctEl.innerText = `${pct}%`;
                    if (liveText) liveText.innerText = data.statusText || `동기화 진행 중 (${pct}%)...`;
                    if (completedInfoEl && data.startedAt) {
                        completedInfoEl.style.display = 'flex';
                        if (completedTimeEl) completedTimeEl.innerText = `⏱️ 동기화 시작: ${fmtFullTimestamp(data.startedAt)}`;
                        if (elapsedTimeEl) elapsedTimeEl.innerText = `경과: ${fmtDuration(data.startedAt, new Date().toISOString())}`;
                    }
                    
                    if (syncBtn) {
                        syncBtn.disabled = true;
                        syncBtn.style.opacity = '0.7';
                        syncBtn.innerHTML = `<span>⏳</span> <span>동기화 진행 중 [${step}/4] (${pct}%)</span>`;
                    }
                    if (headerBtn) {
                        headerBtn.disabled = true;
                        headerBtn.style.opacity = '0.7';
                        headerBtn.innerHTML = `<span>⏳</span> 수집 중 (${pct}%)`;
                    }
                    setSapCancelButtons(true, !!data.cancelRequested);

                    resetCardHighlights();
                    const stepCardId = step === 1 ? 'sap-card-1840' : (step === 2 ? 'sap-card-comp-1840' : (step === 3 ? 'sap-card-1842' : 'sap-card-comp-1842'));
                    const activeCardIds = Array.isArray(data.activeCards) && data.activeCards.length > 0 ? data.activeCards : [stepCardId];
                    activeCardIds.forEach(cardId => {
                        const activeCard = document.getElementById(cardId);
                        if (activeCard) {
                            activeCard.style.borderColor = '#38bdf8';
                            activeCard.style.background = 'rgba(56, 189, 248, 0.12)';
                        }
                    });
                } else {
                    resetCardHighlights();
                    setSapCancelButtons(false);
                    if (syncBtn) {
                        syncBtn.disabled = false;
                        syncBtn.style.opacity = '1';
                        syncBtn.innerHTML = '<span>🚀</span> <span>SAP 최신 데이터 동기화 시작</span>';
                    }
                    if (headerBtn) {
                        headerBtn.disabled = false;
                        headerBtn.style.opacity = '1';
                        headerBtn.innerHTML = '<span>🔄</span> <span>SAP 최신 동기화</span>';
                    }

                    if (data.error) {
                        if (badge) {
                            badge.style.background = 'rgba(239, 68, 68, 0.2)';
                            badge.style.color = '#f87171';
                            badge.innerText = '오류 발생';
                        }
                        if (progressBox) progressBox.style.display = 'block';
                        if (pctEl) pctEl.innerText = '중단';
                        if (data.cancelled) {
                            if (badge) { badge.style.background = 'rgba(148, 163, 184, 0.2)'; badge.style.color = '#cbd5e1'; badge.innerText = '사용자 중단'; }
                            if (liveText) liveText.innerHTML = '<span style="color: #fbbf24">⏹ 동기화를 중단했습니다. 기존 데이터는 그대로 유지됩니다.</span>';
                        } else if (liveText) liveText.innerHTML = `<span style="color: var(--danger)">❌ ${data.error}</span>`;
                        if (completedInfoEl && effectiveFinishedAt) {
                            completedInfoEl.style.display = 'flex';
                            if (completedTimeEl) completedTimeEl.innerText = `🕒 최근 업데이트 완료: ${fmtFullTimestamp(effectiveFinishedAt)}`;
                        }
                    } else if (effectiveFinishedAt) {
                        const finDate = new Date(effectiveFinishedAt);
                        const shortFinStr = `${finDate.getMonth()+1}/${finDate.getDate()} ${String(finDate.getHours()).padStart(2,'0')}:${String(finDate.getMinutes()).padStart(2,'0')}`;
                        if (badge) {
                            badge.style.background = 'rgba(16, 185, 129, 0.2)';
                            badge.style.color = '#34d399';
                            badge.innerText = `동기화 완료 (${shortFinStr})`;
                        }
                        if (progressBox) progressBox.style.display = 'block';
                        if (progressBar) progressBar.style.width = '100%';
                        if (pctEl) pctEl.innerText = '100%';
                        if (liveText) liveText.innerHTML = '<span style="color: #34d399">✅ 4개 파일 최신 동기화 완료!</span>';
                        if (completedInfoEl) {
                            completedInfoEl.style.display = 'flex';
                            if (completedTimeEl) {
                                completedTimeEl.innerText = `🕒 최근 업데이트 완료: ${fmtFullTimestamp(effectiveFinishedAt)}`;
                            }
                            if (elapsedTimeEl) {
                                const dur = fmtDuration(effectiveStartedAt, effectiveFinishedAt);
                                elapsedTimeEl.innerText = dur ? `(소요: ${dur})` : '';
                            }
                        }
                        const mainTimeEl = document.getElementById('sap-last-sync-time');
                        if (mainTimeEl) {
                            mainTimeEl.textContent = `(최근 업데이트 완료: ${fmtFullTimestamp(effectiveFinishedAt)})`;
                        }
                        // 방금 동기화가 완료된 시점에만 1회 로드 (12초 폴링마다 중복 재로드 방지)
                        if (lastHandledSyncFinishedAt === null) {
                            lastHandledSyncFinishedAt = effectiveFinishedAt;
                            if (wasSyncRunning && typeof loadSavedSapFiles === 'function') {
                                loadSavedSapFiles();
                            }
                        } else if (lastHandledSyncFinishedAt !== effectiveFinishedAt) {
                            lastHandledSyncFinishedAt = effectiveFinishedAt;
                            if (typeof loadSavedSapFiles === 'function') {
                                loadSavedSapFiles();
                            }
                        }
                        wasSyncRunning = false;
                    }

                    if (sapSyncPollingInterval) {
                        clearInterval(sapSyncPollingInterval);
                        sapSyncPollingInterval = null;
                    }
                }
            } catch (e) {
                console.warn('[fetchSapSyncStatus] error:', e);
            }
        }

        // 사내망 열려있는 모든 브라우저에서 관리자의 SAP 동기화 완료를 실시간 감지하여 자동 반영 (12초 주기)
        setInterval(fetchSapSyncStatus, 12000);

        // ==========================================
        // [사내망 공유 및 관리자 보안 제어 시스템]
        // ==========================================
        let currentAuth = { isAdmin: false, isLocal: false, hostIp: '127.0.0.1' };

        function getAdminHeaders(extra = {}) {
            const token = localStorage.getItem('mps_admin_token') || '';
            const headers = { ...extra };
            if (token) headers['x-admin-token'] = token;
            return headers;
        }

        async function checkAuthStatus() {
            try {
                const res = await fetch('/api/auth/status', {
                    headers: getAdminHeaders()
                });
                if (res.ok) {
                    const data = await res.json();
                    if (data.success) {
                        currentAuth = data;
                        applyAuthUI();
                    }
                }
            } catch (e) {
                console.warn('[checkAuthStatus] Error:', e);
            }
        }

        function applyAuthUI() {
            const badge = document.getElementById('auth-status-badge');
            const headerSyncBtn = document.getElementById('header-sap-sync-btn');
            const sapSyncBtn = document.getElementById('sap-sync-btn');
            const syncLockNotice = document.getElementById('admin-sync-lock-notice');
            const btnShutdown = document.getElementById('btn-shutdown');
            const dropZoneLockBadge = document.getElementById('admin-upload-lock-badge');

            if (currentAuth.isAdmin) {
                if (badge) {
                    const authType = currentAuth.isLocal ? '호스트 PC' : '원격 인증됨';
                    badge.style.background = 'rgba(245, 158, 11, 0.2)';
                    badge.style.color = '#fbbf24';
                    badge.style.border = '1px solid rgba(245, 158, 11, 0.4)';
                    badge.innerHTML = `<span>👑</span> <span>관리자 모드 (${authType})</span>` +
                        (!currentAuth.isLocal ? ` <button onclick="logoutAdmin()" style="background:transparent; border:none; color:#fef08a; cursor:pointer; font-size:0.72rem; text-decoration:underline; margin-left:4px;">로그아웃</button>` : '');
                }
                if (headerSyncBtn) headerSyncBtn.style.display = 'flex';
                if (btnShutdown) btnShutdown.style.display = 'flex';
                if (sapSyncBtn) sapSyncBtn.style.display = 'flex';
                if (syncLockNotice) syncLockNotice.style.display = 'none';
                if (dropZoneLockBadge) dropZoneLockBadge.style.display = 'none';
                setViewerLayout(false);
            } else {
                if (badge) {
                    badge.style.background = 'rgba(59, 130, 246, 0.2)';
                    badge.style.color = '#93c5fd';
                    badge.style.border = '1px solid rgba(59, 130, 246, 0.4)';
                    badge.innerHTML = `<span>👀</span> <span>사내 조회 모드 (읽기 전용)</span>` +
                        ` <button onclick="openAdminLoginModal()" style="background:rgba(255,255,255,0.15); border:1px solid rgba(255,255,255,0.25); color:#ffffff; cursor:pointer; font-size:0.72rem; padding:2px 6px; border-radius:4px; margin-left:6px; font-weight:600;" title="관리자 PIN 번호 인증">🔑 관리자 인증</button>`;
                }
                if (headerSyncBtn) headerSyncBtn.style.display = 'none';
                if (btnShutdown) btnShutdown.style.display = 'none';
                if (sapSyncBtn) sapSyncBtn.style.display = 'none';
                if (syncLockNotice) syncLockNotice.style.display = 'flex';
                if (dropZoneLockBadge) dropZoneLockBadge.style.display = 'block';
                setViewerLayout(true);
            }
            if (typeof renderSavedFilesList === 'function' && savedMpsFiles && savedMpsFiles.length > 0) {
                renderSavedFilesList();
            }
        }

        // 팀원(조회 전용): 파일 업로드·서버 파일 목록·SAP 동기화 영역을 숨기고 상태 줄만 표시
        // (최신 MPS는 자동으로 분석되고, MPS 버전 비교는 아래 요약 화면에서 가능)
        function setViewerLayout(isViewer) {
            const area = document.getElementById('action-area');
            const bar = document.getElementById('viewer-quickbar');
            if (area) area.style.display = isViewer ? 'none' : '';
            if (bar) bar.style.display = isViewer ? 'flex' : 'none';
        }

        function setViewerInfo({ syncAt, mpsFile } = {}) {
            if (syncAt) {
                const d = new Date(syncAt);
                const el = document.getElementById('viewer-sync-time');
                if (el && !isNaN(d.getTime())) el.textContent = `${d.getMonth() + 1}/${d.getDate()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
            }
            if (mpsFile) renderViewerPlanSelect();
        }

        // 상태 줄의 계획 선택 목록 (팀원도 다른 MPS 계획을 골라 볼 수 있음)
        function renderViewerPlanSelect() {
            const sel = document.getElementById('viewer-mps-select');
            if (!sel || !savedMpsFiles || !savedMpsFiles.length) return;
            const cur = selectedSavedFile || '';
            const newest = savedMpsFiles[0].filename;
            sel.innerHTML = savedMpsFiles.map(f => {
                const name = f.filename.replace(/\.xlsx$/i, '');
                return `<option value="${escapeHtmlText(f.filename)}"${f.filename === cur ? ' selected' : ''}>${escapeHtmlText(name)}${f.filename === newest ? ' (최신)' : ''}</option>`;
            }).join('');
            const tag = document.getElementById('viewer-mps-latest-tag');
            if (tag) tag.style.display = cur === newest ? 'inline-block' : 'none';
        }

        function viewerSelectPlan(filename) {
            if (!filename || filename === selectedSavedFile) return;
            selectSavedFile(filename);
            startExtraction();
        }

        function handleUploadClick() {
            if (!currentAuth.isAdmin) {
                alert('사내 조회 모드에서는 서버에 저장된 MPS 계획을 선택하여 확인하실 수 있습니다.\n\n(신규 엑셀 파일 등록 및 ERP 동기화는 관리자 전용 기능입니다. 우측 [서버 저장된 파일 목록]에서 원하는 계획을 클릭해 주세요.)');
                return;
            }
            document.getElementById('file-input').click();
        }

        function openAdminLoginModal() {
            const overlay = document.getElementById('admin-login-overlay');
            const input = document.getElementById('admin-pin-input');
            const err = document.getElementById('admin-login-error');
            if (err) err.style.display = 'none';
            if (input) input.value = '';
            if (overlay) overlay.style.display = 'flex';
            setTimeout(() => { if (input) input.focus(); }, 100);
        }

        function closeAdminLoginModal() {
            const overlay = document.getElementById('admin-login-overlay');
            if (overlay) overlay.style.display = 'none';
        }

        async function submitAdminPin() {
            const input = document.getElementById('admin-pin-input');
            const err = document.getElementById('admin-login-error');
            const btn = document.getElementById('admin-pin-submit-btn');
            const pin = input ? input.value.trim() : '';
            if (!pin) {
                if (err) { err.textContent = 'PIN 번호를 입력해주세요.'; err.style.display = 'block'; }
                return;
            }
            if (btn) { btn.disabled = true; btn.textContent = '인증 중...'; }
            try {
                const res = await fetch('/api/auth/verify-pin', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ pin })
                });
                const data = await res.json();
                if (data.success && data.token) {
                    localStorage.setItem('mps_admin_token', data.token);
                    closeAdminLoginModal();
                    await checkAuthStatus();
                    alert('👑 관리자 인증이 완료되었습니다.\nSAP ERP 동기화 및 관리 기능이 활성화되었습니다.');
                } else {
                    if (err) { err.textContent = data.error || 'PIN 번호가 일치하지 않습니다.'; err.style.display = 'block'; }
                }
            } catch (e) {
                if (err) { err.textContent = '서버 통신 오류: ' + e.message; err.style.display = 'block'; }
            } finally {
                if (btn) { btn.disabled = false; btn.textContent = '인증 확인'; }
            }
        }

        function logoutAdmin() {
            localStorage.removeItem('mps_admin_token');
            checkAuthStatus();
            alert('관리자 모드에서 로그아웃되어 [사내 조회 모드]로 전환되었습니다.');
        }

        async function triggerSapSync() {
            if (!currentAuth.isAdmin) {
                openAdminLoginModal();
                return;
            }

            // Check if active filters or allData has month information
            let startMonth = null, endMonth = null;
            if (activeFilters && activeFilters.months && activeFilters.months.length > 0) {
                const mList = activeFilters.months.map(m => parseInt(m.replace(/[^0-9]/g, ''))).filter(n => n >= 1 && n <= 12);
                if (mList.length > 0) {
                    const firstM = mList[0];
                    const lastM = mList[mList.length - 1];
                    const y = new Date().getFullYear();
                    const y1 = firstM < 6 && lastM >= 6 ? y + 1 : y;
                    const y2 = lastM < firstM ? y + 1 : y;
                    startMonth = `${y}.${String(firstM).padStart(2, '0')}`;
                    endMonth = `${y2}.${String(lastM).padStart(2, '0')}`;
                }
            } else if (typeof allData !== 'undefined' && Array.isArray(allData) && allData.length > 0) {
                const allMonths = new Set();
                allData.forEach(r => {
                    if (r.month) {
                        const m = parseInt(String(r.month).replace(/[^0-9]/g, ''));
                        if (m >= 1 && m <= 12) allMonths.add(m);
                    }
                });
                const sortedM = Array.from(allMonths).sort((a, b) => a - b);
                if (sortedM.length > 0) {
                    const y = new Date().getFullYear();
                    startMonth = `${y}.${String(sortedM[0]).padStart(2, '0')}`;
                    endMonth = `${y}.${String(sortedM[sortedM.length - 1]).padStart(2, '0')}`;
                }
            }

            const promptDates = startMonth && endMonth ? `\n(수집 대상 기간: ${startMonth} ~ ${endMonth})` : "";
            const confirmMsg = 
                "SAP ERP 최신 소요 결합 데이터를 지금 즉시 자동으로 수집하시겠습니까?" + promptDates + "\n\n" +
                "■ 원스톱 수집 파이프라인:\n" +
                " 1. 남산(1840) 생산계획 데이터 수집 (ZPPM6680)\n" +
                " 2. 남산(1840) 가공품 소요량 데이터 수집 (ZPPR6470)\n" +
                " 3. 성주(1842) 생산계획 데이터 수집 (ZPPM6680)\n" +
                " 4. 성주(1842) 가공품 소요량 데이터 수집 (ZPPR6470)\n\n" +
                "※ 중요: SAP Logon이 켜져 있고 시스템에 로그인된 상태여야 합니다.";

            if (!confirm(confirmMsg)) return;

            // Instant UI feedback
            const progressBox = document.getElementById('sap-sync-progress-box');
            const progressBar = document.getElementById('sap-sync-progress-bar');
            const pctEl = document.getElementById('sap-sync-pct');
            const liveText = document.getElementById('sap-sync-live-text');
            const syncBtn = document.getElementById('sap-sync-btn');
            const badge = document.getElementById('sap-sync-badge');

            if (progressBox) progressBox.style.display = 'block';
            if (progressBar) progressBar.style.width = '5%';
            if (pctEl) pctEl.innerText = '0%';
            if (liveText) liveText.innerText = '동기화 작업 요청 및 SAP 연결 확인 중...';
            if (badge) {
                badge.style.background = 'rgba(234, 179, 8, 0.2)';
                badge.style.color = '#facc15';
                badge.innerText = '시작 중 (0%)';
            }
            if (syncBtn) {
                syncBtn.disabled = true;
                syncBtn.style.opacity = '0.7';
                syncBtn.innerHTML = '<span>⏳</span> <span>SAP 동기화 시작 중...</span>';
            }

            try {
                const res = await fetch('/api/sync-sap', {
                    method: 'POST',
                    headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                    body: JSON.stringify({ startMonth, endMonth })
                });
                const data = await res.json();
                if (data.success) {
                    if (sapSyncPollingInterval) clearInterval(sapSyncPollingInterval);
                    sapSyncPollingInterval = setInterval(fetchSapSyncStatus, 1500);
                    fetchSapSyncStatus();
                } else {
                    if (progressBox) progressBox.style.display = 'none';
                    if (syncBtn) { syncBtn.disabled = false; syncBtn.style.opacity = '1'; syncBtn.innerHTML = '<span>🚀</span> <span>SAP 최신 데이터 동기화 시작</span>'; }
                    alert('동기화 요청 실패: ' + data.error);
                }
            } catch (e) {
                if (progressBox) progressBox.style.display = 'none';
                if (syncBtn) { syncBtn.disabled = false; syncBtn.style.opacity = '1'; syncBtn.innerHTML = '<span>🚀</span> <span>SAP 최신 데이터 동기화 시작</span>'; }
                alert('서버 연결 실패: ' + e.message);
            }
        }

        let sapDiffHistoryList = [];
        let sapDiffCurrentResult = null;
        let currentDiffPlant = 'ALL';
        let currentDiffType = 'ALL';
        let diffGroupMode = true;

        function toggleDiffGroupMode() {
            diffGroupMode = !diffGroupMode;
            const btn = document.getElementById('diff-group-mode-btn');
            if (btn) {
                if (diffGroupMode) {
                    btn.style.background = 'rgba(139, 92, 246, 0.18)';
                    btn.style.color = '#8b5cf6';
                    btn.style.borderColor = '#8b5cf6';
                    btn.innerHTML = '<span>🔗 호기별 유사품명 묶음 보기 (A➔B)</span>';
                } else {
                    btn.style.background = 'transparent';
                    btn.style.color = 'var(--text-secondary)';
                    btn.style.borderColor = 'var(--border-color)';
                    btn.innerHTML = '<span>📋 개별 항목 따로 보기</span>';
                }
            }
            if (!diffGroupMode && currentDiffType === 'REPLACED') {
                setDiffTypeFilter('ALL');
                return;
            }
            if ( sapDiffCurrentResult && sapDiffCurrentResult.summary ) {
                updateDiffKpis(sapDiffCurrentResult.summary);
            }
            renderSapDiffTable();
        }

        async function openSapDiffModal() {
            const overlay = document.getElementById('sap-diff-overlay');
            if (overlay) overlay.display = 'flex';
            if (overlay) overlay.style.display = 'flex';
            loadDiffEmailConfig();
            await loadSapDiffHistory();
        }

        function toggleDiffEmailPanel() {
            const bar = document.getElementById('diff-email-config-bar');
            if (!bar) return;
            const isHidden = bar.style.display === 'none' || !bar.style.display;
            bar.style.display = isHidden ? 'block' : 'none';
            if (isHidden) {
                loadDiffEmailConfig();
            }
        }

        let currentMailConfig = null;

        function fmtShortDateTime(iso) {
            if (!iso) return '';
            const d = new Date(iso);
            return `${d.getMonth() + 1}/${d.getDate()}(${'일월화수목금토'[d.getDay()]}) ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
        }

        function updateDiffEmailStatusUI(cfg) {
            if (!cfg) return;
            currentMailConfig = cfg;
            const sc = cfg.schedule || {};
            const set = (id, prop, val) => { const el = document.getElementById(id); if (el && val !== undefined && val !== null) el[prop] = val; };

            set('diff-email-enabled', 'checked', !!cfg.autoAfterSync);
            set('diff-email-to', 'value', cfg.to || '');
            set('diff-email-cc', 'value', cfg.cc || '');
            set('diff-email-sent-mode', 'value', cfg.sentMode || 'mark');
            set('mail-test-mode', 'checked', !!cfg.testMode);
            set('mail-test-to', 'value', cfg.testTo || '');
            set('mail-admin-to', 'value', cfg.adminTo || '');
            set('mail-max-rows', 'value', cfg.maxBodyRows || 150);
            set('mail-hold', 'value', cfg.holdThreshold || 800);
            set('mail-failure-alert', 'checked', cfg.failureAlert !== false);
            set('mail-schedule-time', 'value', sc.time || '07:00');
            set('mail-schedule-sync', 'checked', !!sc.syncBefore);
            set('mail-schedule-weekdays', 'checked', sc.weekdaysOnly !== false);
            set('mail-schedule-lead-label', 'textContent', sc.leadMinutes || 25);
            const cvm = cfg.cvMail || {};
            set('mail-cv-enabled', 'checked', !!cvm.enabled);
            set('mail-cv-test-only', 'checked', cvm.testOnly !== false);
            set('mail-cv-status', 'textContent', (cvm.lastStatus ? `최근: ${cvm.lastStatus}` : '아직 발송 이력 없음') + (cvm.newMonthStatus ? ` · 새 달 메일: ${cvm.newMonthStatus}` : ''));

            const toggle = document.getElementById('mail-schedule-toggle');
            if (toggle) {
                toggle.textContent = sc.enabled ? 'ON' : 'OFF';
                toggle.classList.toggle('on', !!sc.enabled);
            }
            const nextEl = document.getElementById('mail-schedule-next');
            if (nextEl) {
                const rt = cfg.scheduleRuntime || {};
                if (rt.running) {
                    nextEl.textContent = `▶ 예약 실행 중: ${rt.message || ''}`;
                } else if (sc.enabled && cfg.nextSchedule) {
                    const n = cfg.nextSchedule;
                    const dataInfo = sc.syncBefore
                        ? ''
                        : ` · 기준 데이터: ${cfg.currentDataAt ? fmtShortDateTime(new Date(cfg.currentDataAt).toISOString()) + ' 수집분' : '없음'}`
                          + ((cfg.lastMailedDataAt && cfg.currentDataAt && cfg.currentDataAt <= cfg.lastMailedDataAt) ? ' (이미 발송됨 → 퇴근 전 동기화 필요)' : '');
                    nextEl.textContent = `다음 실행: ${n.syncStartAt ? `동기화 ${fmtShortDateTime(n.syncStartAt)} 시작 → ` : ''}메일 ${fmtShortDateTime(n.sendAt)} 발송` + dataInfo + (cfg.testMode ? ' (테스트 모드: 테스트 수신자에게만)' : ` (수신: ${cfg.to || '-'})`);
                } else {
                    nextEl.textContent = '예약 발송이 꺼져 있습니다. (ON으로 바꾸면 위 시각에 자동 실행)';
                }
                if (cfg.lastScheduleStatus) nextEl.textContent += `  ·  최근 예약 결과: ${cfg.lastScheduleStatus}`;
            }

            const btnLabel = document.getElementById('diff-email-btn-label');
            if (btnLabel) {
                btnLabel.textContent = `메일 설정 (${cfg.testMode ? '테스트' : '팀 발송'} · 예약 ${sc.enabled ? 'ON' : 'OFF'})`;
            }
            const statusEl = document.getElementById('diff-email-last-status');
            if (statusEl) {
                if (cfg.lastSentAt) {
                    statusEl.textContent = `🕒 최근 발송: ${fmtShortDateTime(cfg.lastSentAt)} · ${cfg.lastSentStatus || ''}`;
                } else if (cfg.lastSentStatus) {
                    statusEl.textContent = `ℹ️ ${cfg.lastSentStatus}`;
                } else {
                    statusEl.textContent = cfg.testMode ? '🧪 테스트 모드: 메일은 테스트 수신자에게만 발송됩니다.' : '';
                }
            }
        }

        async function loadDiffEmailConfig() {
            try {
                const res = await fetch('/api/sap-diff/email-config');
                const data = await res.json();
                if (data.success && data.config) {
                    updateDiffEmailStatusUI(data.config);
                }
            } catch (e) {}
        }

        function collectMailConfigFromUI() {
            const val = id => (document.getElementById(id)?.value || '').trim();
            const chk = id => !!document.getElementById(id)?.checked;
            return {
                autoAfterSync: chk('diff-email-enabled'),
                testMode: chk('mail-test-mode'),
                testTo: val('mail-test-to'),
                to: val('diff-email-to'),
                cc: val('diff-email-cc'),
                adminTo: val('mail-admin-to'),
                sentMode: document.getElementById('diff-email-sent-mode')?.value || 'mark',
                maxBodyRows: Number(val('mail-max-rows')) || 150,
                holdThreshold: Number(val('mail-hold')) || 800,
                failureAlert: chk('mail-failure-alert'),
                cvMail: { enabled: chk('mail-cv-enabled'), testOnly: chk('mail-cv-test-only') },
                schedule: {
                    time: val('mail-schedule-time') || '07:00',
                    syncBefore: chk('mail-schedule-sync'),
                    weekdaysOnly: chk('mail-schedule-weekdays')
                }
            };
        }

        // CV Note 변경 메일: 미리보기 / 나에게 테스트 발송 (팀 발송은 예약 발송으로만)
        async function previewCvNoteMail() {
            try {
                const res = await fetch('/api/cv-notes/preview-email', { method: 'POST', headers: getAdminHeaders({ 'Content-Type': 'application/json' }), body: '{}' });
                const d = await res.json();
                if (!res.ok || !d.success) { alert('미리보기 실패: ' + (d.error || '권한 없음')); return; }
                const wrap = document.createElement('div');
                wrap.innerHTML = `<div style="font-size:0.8rem; color:var(--text-secondary); margin-bottom:8px;">제목: <b>${escapeHtmlText(d.subject)}</b> · 받는 사람: ${escapeHtmlText(d.to || '(없음)')}${d.cc ? ' · 참조: ' + escapeHtmlText(d.cc) : ''}</div>`
                    + (d.count ? `<div style="background:#fff; color:#0f172a; border-radius:8px; padding:14px; max-height:65vh; overflow:auto;">${d.html}</div>` : '<div style="padding:20px; text-align:center;">최근 수집에서 바뀐 CV Note가 없어 메일을 보내지 않습니다.</div>');
                openAppModal('👁 CV Note 변경 메일 미리보기 (발송 안 함)', wrap);
            } catch (e) { alert('미리보기 실패: ' + e.message); }
        }

        async function previewNewMonthCvMail() {
            try {
                const res = await fetch('/api/cv-notes/new-month-preview', { method: 'POST', headers: getAdminHeaders({ 'Content-Type': 'application/json' }), body: '{}' });
                const d = await res.json();
                if (!res.ok || !d.success) { alert('미리보기 실패: ' + (d.error || '권한 없음')); return; }
                const wrap = document.createElement('div');
                wrap.innerHTML = d.html
                    ? `<div style="font-size:0.8rem; color:var(--text-secondary); margin-bottom:8px;">예시: <b>${escapeHtmlText(d.file)}</b> 기준 새 달 ${escapeHtmlText((d.newMonths || []).join(', '))} · 실제 발송은 새 '-1' 파일이 들어온 뒤 07:00에 1회</div><div style="background:#fff; color:#0f172a; border-radius:8px; padding:14px; max-height:65vh; overflow:auto;">${d.html}</div>`
                    : `<div style="padding:20px; text-align:center;">${escapeHtmlText(d.reason || '새로 추가된 달이 없습니다.')}</div>`;
                openAppModal('🗓 ' + (d.subject || '새 달 CV NOTE') + ' (미리보기 · 발송 안 함)', wrap);
            } catch (e) { alert('미리보기 실패: ' + e.message); }
        }

        async function sendCvNoteMailToMe() {
            if (!confirm('최근 수집에서 바뀐 CV Note를 테스트 수신자(본인)에게 메일로 보낼까요?')) return;
            try {
                const res = await fetch('/api/cv-notes/send-email', { method: 'POST', headers: getAdminHeaders({ 'Content-Type': 'application/json' }), body: '{}' });
                const d = await res.json();
                if (!res.ok || !d.success) { alert('발송 실패: ' + (d.error || d.reason || '권한 없음')); return; }
                showToast(d.sent ? `✉ CV Note 변경 ${d.count}건을 ${d.to}에게 보냈습니다.` : (d.reason || '보낼 내용이 없습니다.'));
            } catch (e) { alert('발송 실패: ' + e.message); }
        }

        async function postMailConfig(body, okMessage) {
            try {
                const res = await fetch('/api/sap-diff/email-config', {
                    method: 'POST',
                    headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                    body: JSON.stringify(body)
                });
                const data = await res.json();
                if (!res.ok || !data.success) {
                    alert('설정 저장 실패: ' + (data.error || '권한 없음'));
                    return false;
                }
                updateDiffEmailStatusUI(data.config);
                if (okMessage) showToast(okMessage);
                return true;
            } catch (e) {
                alert('서버 오류: ' + e.message);
                return false;
            }
        }

        async function saveDiffEmailConfigUI() {
            const body = collectMailConfigFromUI();
            if (body.testMode && !body.testTo) {
                alert('테스트 모드에서는 테스트 수신자 이메일을 입력해 주세요.');
                return;
            }
            if (!body.testMode && !confirm(`테스트 모드를 끄면 메일이 팀 수신자에게 발송됩니다.\n\n받는 사람: ${body.to || '(미입력)'}\n참조: ${body.cc || '-'}\n\n저장하시겠습니까?`)) return;
            await postMailConfig(body, '✅ 메일 · 예약 발송 설정이 저장되었습니다.');
        }

        // 예약 발송 ON/OFF (누르면 바로 저장)
        async function toggleMailSchedule() {
            const cfg = currentMailConfig || {};
            const turningOn = !(cfg.schedule && cfg.schedule.enabled);
            const ui = collectMailConfigFromUI();
            if (turningOn) {
                const who = ui.testMode ? `테스트 수신자(${ui.testTo || '미입력'})` : `팀 수신자(${ui.to || '미입력'})`;
                if (!confirm(`매일 ${ui.schedule.time}에 설변 메일 예약 발송을 켭니다.\n\n· 수신: ${who}\n· ${ui.schedule.syncBefore ? '발송 전에 SAP 동기화를 먼저 실행합니다 (SAP 로그인 상태 필요)' : '동기화 없이 마지막 동기화 데이터로 발송합니다 → 퇴근 전에 [SAP 최신 데이터 동기화]를 눌러 두세요 (새 동기화가 없으면 발송 생략 + 알림)'}\n· ${ui.schedule.weekdaysOnly ? '평일만' : '매일'}\n\n발송 시각에 PC(절전 해제)와 대시보드 서버, Outlook이 켜져 있어야 합니다. 켜시겠습니까?`)) return;
            }
            await postMailConfig({ ...ui, schedule: { ...ui.schedule, enabled: turningOn } }, turningOn ? '⏰ 예약 발송을 켰습니다.' : '⏸ 예약 발송을 껐습니다.');
        }

        // ==========================================
        // [CV Note] ZPPM6860_1 특별 시방·설변 메모 (저녁 동기화 때 남산 자체 라인 S/O만 수집)
        // ==========================================
        let cvNotesData = { notes: {}, changes: [], updatedAt: null, lastRunAt: null };
        let cvChangesBySo = {};
        const CV_RECENT_DAYS = 7;

        async function loadCvNotes() {
            try {
                const res = await fetch('/api/cv-notes');
                if (!res.ok) return;
                const data = await res.json();
                if (!data.success) return;
                cvNotesData = data;
                cvChangesBySo = {};
                (data.changes || []).forEach(c => { (cvChangesBySo[c.so] = cvChangesBySo[c.so] || []).push(c); });
                updateCvNoteChangeButton();
            } catch (e) {
                console.warn('[CvNotes] load failed:', e);
            }
        }

        function getRecentCvChanges(days = CV_RECENT_DAYS) {
            const cutoff = Date.now() - days * 86400000;
            return (cvNotesData.changes || []).filter(c => new Date(c.detectedAt).getTime() >= cutoff);
        }

        function updateCvNoteChangeButton() {
            const btn = document.getElementById('cvnote-change-btn');
            if (!btn) return;
            const has = Object.keys(cvNotesData.notes || {}).length > 0;
            btn.style.display = has ? 'flex' : 'none';
            const n = new Set(getRecentCvChanges().map(c => c.so)).size;
            const badge = document.getElementById('cvnote-change-count');
            if (badge) {
                badge.textContent = n;
                badge.style.display = n > 0 ? 'inline-block' : 'none';
            }
            document.querySelectorAll('.cvnote-count-badge').forEach(b => {
                b.textContent = n;
                b.style.display = n > 0 ? 'inline-block' : 'none';
            });
        }

        function fmtCvDate(iso) {
            if (!iso) return '-';
            const d = new Date(iso);
            return `${d.getMonth() + 1}/${d.getDate()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
        }

        function cvDiffHtml(c) {
            const add = (c.added || []).map(l => `<div style="color:#059669;">+ ${escapeHtmlText(l)}</div>`).join('');
            const del = (c.removed || []).map(l => `<div style="color:#dc2626; text-decoration: line-through;">- ${escapeHtmlText(l)}</div>`).join('');
            return add + del || '<div style="color:var(--text-secondary);">(줄 순서·공백만 바뀜)</div>';
        }

        function buildCvNoteSection(salesDoc) {
            const so = String(salesDoc || '').trim();
            if (!so) return null;
            const note = (cvNotesData.notes || {})[so];
            if (!note) return null;
            const lines = (note.text || '').split('\n');
            const recent = (cvChangesBySo[so] || []).filter(c => new Date(c.detectedAt).getTime() >= Date.now() - 30 * 86400000);
            const wrap = document.createElement('details');
            wrap.open = true;
            wrap.style.cssText = 'border: 1px solid var(--border-color); border-radius: 8px; padding: 0.55rem 0.85rem; background: var(--surface-hover);';
            const changedBadge = recent.length
                ? `<span style="margin-left:6px; font-size:0.72rem; font-weight:700; padding:1px 7px; border-radius:5px; background:rgba(220,38,38,0.12); color:#dc2626;">최근 변경 ${fmtCvDate(recent[0].detectedAt)}</span>`
                : '';
            const sapChanged = note.changedOn ? ` · SAP 변경 ${escapeHtmlText(note.changedOn)} ${escapeHtmlText(note.changedAt || '')}` : '';
            wrap.innerHTML = `
                <summary style="cursor:pointer; font-weight:700; font-size:0.88rem;">📝 CV Note (특별 시방·설변)${changedBadge}
                    <span style="font-weight:400; font-size:0.74rem; color:var(--text-secondary); margin-left:6px;">${note.text ? lines.length + '줄' : '내용 없음'} · 수집 ${fmtCvDate(note.fetchedAt)}${sapChanged}</span>
                </summary>
                ${recent.length ? `<div style="margin:8px 0 6px; padding:6px 10px; border-left:3px solid #dc2626; background:rgba(220,38,38,0.06); font-size:0.8rem; font-family:Consolas, monospace;">
                    <div style="font-family:inherit; font-weight:700; color:#dc2626; margin-bottom:3px;">이전 수집 대비 바뀐 줄 (${fmtCvDate(recent[0].detectedAt)} 확인)</div>${cvDiffHtml(recent[0])}</div>` : ''}
                <div style="margin-top:6px; max-height:220px; overflow:auto; font-size:0.8rem; line-height:1.55; font-family:Consolas, 'D2Coding', monospace; white-space:pre-wrap;">${note.text ? escapeHtmlText(note.text) : '<span style="color:var(--text-secondary)">CV Note에 입력된 내용이 없습니다.</span>'}</div>`;
            return wrap;
        }

        // 변경 알림: 최근 CV Note가 바뀐 호기 목록
        function openCvNoteChanges() {
            const days = 30;
            const list = getRecentCvChanges(days);
            const soToRow = {};
            [...(rawData || []), ...(unusedData || [])].forEach(r => { if (r.SalesDoc && !soToRow[r.SalesDoc]) soToRow[r.SalesDoc] = r; });
            const wrap = document.createElement('div');
            const rowsHtml = list.length === 0
                ? `<div style="padding:24px; text-align:center; color:var(--text-secondary);">최근 ${days}일 동안 CV Note가 바뀐 S/O가 없습니다.</div>`
                : list.map(c => {
                    const r = soToRow[c.so];
                    const model = r ? (r.isUnmapped ? (r.UnmappedModel || r.Model) : r.Model) || '' : '';
                    const month = r ? r.Month || '' : '';
                    return `<div style="border:1px solid var(--border-color); border-radius:8px; padding:8px 12px; margin-bottom:8px;">
                        <div style="display:flex; flex-wrap:wrap; gap:10px; align-items:baseline; font-size:0.84rem;">
                            <b>${escapeHtmlText(c.serial || '-')}</b>
                            <span>S/O ${escapeHtmlText(c.so)}</span>
                            ${model ? `<span style="color:var(--text-secondary);">${escapeHtmlText(model)} · ${escapeHtmlText(month)}</span>` : ''}
                            <span style="margin-left:auto; color:var(--text-secondary); font-size:0.76rem;">확인 ${fmtCvDate(c.detectedAt)}${c.sapChangedOn ? ' · SAP 변경 ' + escapeHtmlText(c.sapChangedOn) : ''}</span>
                        </div>
                        <div style="margin-top:5px; font-size:0.8rem; font-family:Consolas, monospace;">${cvDiffHtml(c)}</div>
                    </div>`;
                }).join('');
            wrap.innerHTML = `
                <div style="font-size:0.8rem; color:var(--text-secondary); margin-bottom:10px; line-height:1.6;">
                    저녁 SAP 동기화 때 남산 자체 라인·성주 S/O의 CV Note(ZPPM6860_1)를 읽어, <b>이전 수집 내용과 달라진 줄</b>을 보여 줍니다.
                    <span style="color:#059669; font-weight:700;">+ 추가</span> · <span style="color:#dc2626; font-weight:700;">- 삭제</span> ·
                    마지막 수집 ${fmtCvDate(cvNotesData.lastRunAt)} · 보관 S/O ${Object.keys(cvNotesData.notes || {}).length}건
                </div>
                <div style="max-height:62vh; overflow:auto;">${rowsHtml}</div>`;
            openAppModal(`📝 CV Note 변경 내역 (최근 ${days}일 · ${list.length}건)`, wrap);
        }

        function openAppModal(title, bodyNode) {
            closeAppModal();
            const overlay = document.createElement('div');
            overlay.id = 'app-modal-overlay';
            overlay.className = 'app-modal-overlay';
            overlay.onclick = (e) => { if (e.target === overlay) closeAppModal(); };
            const modal = document.createElement('div');
            modal.className = 'app-modal';
            const head = document.createElement('div');
            head.className = 'app-modal-head';
            const t = document.createElement('div');
            t.textContent = title;
            const x = document.createElement('button');
            x.textContent = '✕';
            x.style.cssText = 'background: none; border: none; font-size: 1.1rem; cursor: pointer; color: var(--text-secondary);';
            x.onclick = closeAppModal;
            head.appendChild(t);
            head.appendChild(x);
            const body = document.createElement('div');
            body.className = 'app-modal-body';
            body.appendChild(bodyNode);
            modal.appendChild(head);
            modal.appendChild(body);
            overlay.appendChild(modal);
            document.body.appendChild(overlay);
        }

        function closeAppModal() {
            const el = document.getElementById('app-modal-overlay');
            if (el) el.remove();
        }

        // 메일 미리보기 (발송하지 않음)
        async function previewDiffEmail() {
            const baseId = document.getElementById('sap-diff-base-select')?.value || '';
            const targetId = document.getElementById('sap-diff-target-select')?.value || 'current';
            try {
                const res = await fetch('/api/sap-diff/preview-email', {
                    method: 'POST',
                    headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                    body: JSON.stringify({ baseId, targetId })
                });
                const data = await res.json();
                if (!res.ok || !data.success) { alert('미리보기 실패: ' + (data.error || '권한 없음')); return; }
                if (data.skipped) { alert('발송 대상 없음: ' + data.reason); return; }
                const wrap = document.createElement('div');
                const info = document.createElement('div');
                info.style.cssText = 'font-size: 0.82rem; margin-bottom: 0.6rem; line-height: 1.6;';
                info.innerHTML = `<b>제목</b>: ${escapeHtmlText(data.subject)}<br><b>받는 사람</b>: ${escapeHtmlText(data.to || '(미설정)')}${data.cc ? ` · <b>참조</b>: ${escapeHtmlText(data.cc)}` : ''}${data.test ? ' <span style="color:#d97706; font-weight:700;">[테스트 모드]</span>' : ''}<br>`
                    + (data.held ? `<span style="color:#dc2626; font-weight:700;">⚠️ 설변 ${data.totalRows.toLocaleString()}건이 보류 기준(${data.holdThreshold}건)을 넘어 실제 발송 시에는 보류되고 관리자 알림만 갑니다.</span>` : `설변 ${data.totalRows.toLocaleString()}건 (본문은 상위 일부, 전체는 첨부 엑셀)`);
                const frame = document.createElement('iframe');
                frame.style.cssText = 'width: 100%; height: 70vh; border: 1px solid var(--border-color); border-radius: 6px; background: #fff;';
                frame.srcdoc = data.html;
                wrap.appendChild(info);
                wrap.appendChild(frame);
                openAppModal('👁 메일 미리보기 (발송되지 않음)', wrap);
            } catch (e) {
                alert('미리보기 실패: ' + e.message);
            }
        }

        function escapeHtmlText(s) {
            return String(s == null ? '' : s).replace(/[&<>"']/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));
        }

        async function showActivityLog() {
            try {
                const res = await fetch('/api/activity-log');
                const data = await res.json();
                const box = document.createElement('div');
                const entries = (data && data.entries) || [];
                if (entries.length === 0) {
                    box.textContent = '기록된 작업 이력이 없습니다.';
                } else {
                    const labels = {
                        'sync-start': '동기화 시작', 'sync-done': '동기화 완료', 'sync-fail': '동기화 실패',
                        'mail-sent': '메일 발송', 'mail-skip': '발송 생략', 'mail-hold': '발송 보류', 'mail-fail': '발송 실패', 'mail-config': '설정 변경', 'mail-history-reset': '이력 초기화',
                        'schedule-start': '예약 시작', 'schedule-done': '예약 완료', 'schedule-fail': '예약 실패', 'schedule-missed': '예약 생략',
                        'alert-sent': '알림 발송', 'alert-fail': '알림 실패', 'alert-skip': '알림 생략',
                        'admin-login': '관리자 로그인', 'admin-pin': 'PIN 변경', 'server-stop': '서버 종료'
                    };
                    const table = document.createElement('table');
                    table.style.cssText = 'width: 100%; border-collapse: collapse; font-size: 0.8rem;';
                    table.innerHTML = '<thead><tr style="text-align: left; border-bottom: 1px solid var(--border-color);"><th style="padding: 6px;">일시</th><th style="padding: 6px;">구분</th><th style="padding: 6px;">내용</th></tr></thead>';
                    const tb = document.createElement('tbody');
                    entries.forEach(en => {
                        const tr = document.createElement('tr');
                        tr.style.borderBottom = '1px solid var(--border-color)';
                        const bad = /fail|hold/.test(en.type);
                        tr.innerHTML = `<td style="padding: 6px; white-space: nowrap; color: var(--text-secondary);">${new Date(en.at).toLocaleString('ko-KR')}</td><td style="padding: 6px; white-space: nowrap; font-weight: 700; color: ${bad ? '#dc2626' : 'var(--text-primary)'};">${escapeHtmlText(labels[en.type] || en.type)}</td><td style="padding: 6px;">${escapeHtmlText(en.message)}</td>`;
                        tb.appendChild(tr);
                    });
                    table.appendChild(tb);
                    box.appendChild(table);
                }
                openAppModal('📜 작업 이력 (최근 100건)', box);
            } catch (e) {
                alert('작업 이력 조회 실패: ' + e.message);
            }
        }

        async function changeAdminPin() {
            const p1 = prompt('새 관리자 PIN을 입력하세요 (6~32자, 영문/숫자/기호)');
            if (!p1) return;
            const p2 = prompt('확인을 위해 한 번 더 입력하세요');
            if (p1 !== p2) { alert('두 입력이 일치하지 않습니다.'); return; }
            try {
                const res = await fetch('/api/auth/change-pin', {
                    method: 'POST',
                    headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                    body: JSON.stringify({ newPin: p1 })
                });
                const data = await res.json();
                alert(data.success ? '✅ 관리자 PIN이 변경되었습니다.' : ('변경 실패: ' + (data.error || '권한 없음')));
            } catch (e) {
                alert('변경 실패: ' + e.message);
            }
        }

        async function resetSentDiffHistoryUI() {
            if (!confirm('정말 지금까지의 메일 발송 이력을 초기화하시겠습니까?\n초기화하면 다음 메일 발송 시 모든 변동 항목이 신규(NEW)로 전송됩니다.')) return;
            try {
                const res = await fetch('/api/sap-diff/reset-sent-history', {
                    method: 'POST',
                    headers: getAdminHeaders({ 'Content-Type': 'application/json' })
                });
                const data = await res.json();
                if (data.success) {
                    if (typeof showToast === 'function') {
                        showToast('✅ 발송 이력이 초기화되었습니다.');
                    } else {
                        alert('발송 이력이 초기화되었습니다.');
                    }
                    loadSapDiffHistory(true);
                } else {
                    alert('초기화 실패: ' + (data.error || '권한 없음'));
                }
            } catch (e) {
                alert('서버 오류: ' + e.message);
            }
        }

        async function sendDiffEmailNow() {
            const cfg = collectMailConfigFromUI();
            const baseId = document.getElementById('sap-diff-base-select')?.value || '';
            const targetId = document.getElementById('sap-diff-target-select')?.value || 'current';
            const saved = currentMailConfig || {};
            const who = saved.testMode ? `테스트 수신자 ${saved.testTo || '(미설정)'}` : `팀 수신자 ${saved.to || '(미설정)'}${saved.cc ? ` / 참조 ${saved.cc}` : ''}`;
            if (JSON.stringify({ t: cfg.testMode, a: cfg.testTo, b: cfg.to, c: cfg.cc }) !== JSON.stringify({ t: !!saved.testMode, a: saved.testTo || '', b: saved.to || '', c: saved.cc || '' })) {
                alert('수신자 설정이 바뀌었습니다. 먼저 [💾 설정 저장]을 눌러 주세요.');
                return;
            }
            if (!confirm(`지금 설변 메일을 발송합니다.\n\n받는 사람: ${who}\n\n발송하시겠습니까?`)) return;
            const btn = document.getElementById('diff-send-now-btn');
            if (btn) {
                btn.disabled = true;
                btn.innerHTML = '<span>⏳</span> <span>발송 중...</span>';
            }
            try {
                const res = await fetch('/api/sap-diff/send-email', {
                    method: 'POST',
                    headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                    body: JSON.stringify({ baseId, targetId })
                });
                const data = await res.json();
                if (!res.ok || !data.success) {
                    alert('메일 발송 실패: ' + (data.error || '오류 발생'));
                    return;
                }
                if (data.config) updateDiffEmailStatusUI(data.config);
                if (data.skipped) {
                    alert((data.held ? '발송 보류: ' : '발송 생략: ') + data.reason);
                } else {
                    showToast(`📧 메일 발송 완료${data.test ? ' (테스트)' : ''} · 수신: ${data.to} · ${data.totalRows}건`);
                }
            } catch (e) {
                alert('메일 발송 실패: ' + e.message);
            } finally {
                if (btn) {
                    btn.disabled = false;
                    btn.innerHTML = '<span>🚀</span> <span>지금 발송</span>';
                }
            }
        }

        function closeSapDiffModal() {
            const overlay = document.getElementById('sap-diff-overlay');
            if (overlay) overlay.style.display = 'none';
        }

        async function loadSapDiffHistory(forceCompare = false) {
            try {
                const res = await fetch('/api/sap-diff/history');
                const data = await res.json();
                if (data.success && data.snapshots) {
                    sapDiffHistoryList = data.snapshots;
                    populateDiffSelects();
                    await runSapDiffCompare();
                }
            } catch (e) {
                console.error('Diff history load error:', e);
            }
        }

        function populateDiffSelects() {
            const baseSelect = document.getElementById('sap-diff-base-select');
            const targetSelect = document.getElementById('sap-diff-target-select');
            if (!baseSelect || !targetSelect) return;

            const prevBase = baseSelect.value;
            const prevTarget = targetSelect.value;

            baseSelect.innerHTML = '';
            targetSelect.innerHTML = '';

            sapDiffHistoryList.forEach(s => {
                const opt1 = document.createElement('option');
                opt1.value = s.id;
                opt1.textContent = s.title;
                baseSelect.appendChild(opt1);

                const opt2 = document.createElement('option');
                opt2.value = s.id;
                opt2.textContent = s.title;
                targetSelect.appendChild(opt2);
            });

            if (prevTarget && sapDiffHistoryList.some(s => s.id === prevTarget)) {
                targetSelect.value = prevTarget;
            } else {
                targetSelect.value = 'current';
            }

            if (prevBase && sapDiffHistoryList.some(s => s.id === prevBase)) {
                baseSelect.value = prevBase;
            } else {
                const nonCurrent = sapDiffHistoryList.filter(s => s.id !== 'current');
                baseSelect.value = nonCurrent.length > 0 ? nonCurrent[0].id : 'current';
            }
        }

        async function runSapDiffCompare() {
            const baseSelect = document.getElementById('sap-diff-base-select');
            const targetSelect = document.getElementById('sap-diff-target-select');
            const baseId = baseSelect ? baseSelect.value : '';
            const targetId = targetSelect ? targetSelect.value : 'current';

            const tbody = document.getElementById('sap-diff-tbody');
            if (tbody) {
                tbody.innerHTML = '<tr><td colspan="13" style="text-align: center; padding: 25px; color: #94a3b8;">동기화 시점 간 소요량 변동(설변) 분석 중...</td></tr>';
            }

            try {
                const res = await fetch('/api/sap-diff/compare', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ baseId, targetId })
                });
                const data = await res.json();
                if (data.success) {
                    sapDiffCurrentResult = data;
                    updateDiffKpis(data.summary);
                    renderSapDiffTable();
                } else {
                    alert('변동 분석 실패: ' + data.error);
                }
            } catch (e) {
                alert('서버 연결 실패: ' + e.message);
            }
        }

        function updateDiffKpis(summary) {
            if (!summary) return;
            const repEl = document.getElementById('diff-kpi-replaced');
            if (repEl) repEl.textContent = Number(summary.totalReplaced || 0).toLocaleString();

            if (diffGroupMode && typeof summary.totalPureNew === 'number') {
                document.getElementById('diff-kpi-new').textContent = Number(summary.totalPureNew || 0).toLocaleString();
                const newSub = document.getElementById('diff-kpi-new-sub');
                if (newSub) newSub.textContent = `건 (전체 ${Number(summary.totalNew || 0)}건)`;

                document.getElementById('diff-kpi-deleted').textContent = Number(summary.totalPureDeleted || 0).toLocaleString();
                const delSub = document.getElementById('diff-kpi-deleted-sub');
                if (delSub) delSub.textContent = `건 (전체 ${Number(summary.totalDeleted || 0)}건)`;
            } else {
                document.getElementById('diff-kpi-new').textContent = Number(summary.totalNew || 0).toLocaleString();
                const newSub = document.getElementById('diff-kpi-new-sub');
                if (newSub) newSub.textContent = '건';

                document.getElementById('diff-kpi-deleted').textContent = Number(summary.totalDeleted || 0).toLocaleString();
                const delSub = document.getElementById('diff-kpi-deleted-sub');
                if (delSub) delSub.textContent = '건';
            }

            document.getElementById('diff-kpi-qty').textContent = Number(summary.totalQtyChanged || 0).toLocaleString();
            document.getElementById('diff-kpi-orders').textContent = Number(summary.totalOrdersAffected || 0).toLocaleString();

            const unregEl = document.getElementById('diff-kpi-unreg');
            const unregSubEl = document.getElementById('diff-kpi-unreg-sub');
            if (unregEl) unregEl.textContent = Number(summary.totalDiffUnregistered || 0).toLocaleString();
            if (unregSubEl) {
                const uniqueAll = Number(summary.uniqueUnregisteredParts || 0);
                unregSubEl.textContent = `건 (전체 초도미등록 ${uniqueAll}품번)`;
            }

            const flowNote = document.getElementById('diff-order-flow-note');
            if (flowNote) {
                const nNew = Number(summary.totalNewOrders || 0), nRem = Number(summary.totalRemovedOrders || 0);
                if (nNew + nRem > 0) {
                    flowNote.style.display = 'block';
                    flowNote.innerHTML = `📦 설변 비교에서 제외된 오더 변동: <b>신규 유입 ${nNew}대</b> (부품 ${Number(summary.newOrderParts || 0).toLocaleString()}종) · <b>종료/조회기간 이탈 ${nRem}대</b> (부품 ${Number(summary.removedOrderParts || 0).toLocaleString()}종) <span style="color: var(--accent-color); font-weight: 600;">→ 목록 보기</span>`;
                } else {
                    flowNote.style.display = 'none';
                }
            }
            const flowBtn = document.getElementById('diff-type-ORDER_FLOW');
            if (flowBtn) flowBtn.textContent = `📦 오더 유입/종료 (${Number(summary.totalNewOrders || 0) + Number(summary.totalRemovedOrders || 0)}대)`;

            const badge = document.getElementById('diff-status-badge');
            if (badge) {
                const total = diffGroupMode ? (summary.totalGroupedChanges ?? summary.totalChanges ?? 0) : (summary.totalChanges || 0);
                if (total > 0) {
                    badge.textContent = `⚠️ 변동 ${total.toLocaleString()}건 감지 (설변교체 ${summary.totalReplaced || 0}쌍 · 미등록 ${summary.totalDiffUnregistered || 0}건)`;
                    badge.style.background = 'rgba(245, 158, 11, 0.2)';
                    badge.style.color = '#fbbf24';
                } else {
                    badge.textContent = `✅ 변동 없음 (동일)`;
                    badge.style.background = 'rgba(16, 185, 129, 0.2)';
                    badge.style.color = '#34d399';
                }
            }
        }

        function setDiffPlantFilter(plant) {
            currentDiffPlant = plant;
            ['ALL', '1840', '1842'].forEach(p => {
                const btn = document.getElementById(`diff-plant-${p}`);
                if (!btn) return;
                if (p === plant) {
                    btn.style.background = 'var(--accent-color)';
                    btn.style.color = 'white';
                    btn.style.border = 'none';
                } else {
                    btn.style.background = 'transparent';
                    btn.style.color = 'var(--text-secondary)';
                    btn.style.border = '1px solid var(--border-color)';
                }
            });
            renderSapDiffTable();
        }

        function setDiffTypeFilter(type) {
            if (type === 'REPLACED' && !diffGroupMode) {
                toggleDiffGroupMode();
            }
            currentDiffType = type;
            ['ALL', 'REPLACED', 'NEW', 'DELETED', 'QTY_CHANGE', 'UNIT_A', 'ORDER_FLOW', 'UNREG_DIFF', 'UNREG_ALL'].forEach(t => {
                const btn = document.getElementById(`diff-type-${t}`);
                if (!btn) return;
                const isUnregBtn = (t === 'UNREG_DIFF' || t === 'UNREG_ALL');
                if (t === type) {
                    btn.style.background = isUnregBtn ? '#f43f5e' : 'var(--accent-color)';
                    btn.style.color = 'white';
                    btn.style.border = 'none';
                } else {
                    btn.style.background = 'transparent';
                    btn.style.color = isUnregBtn ? '#f43f5e' : 'var(--text-secondary)';
                    btn.style.border = isUnregBtn ? '1px solid rgba(244,63,94,0.45)' : '1px solid var(--border-color)';
                }
            });
            renderSapDiffTable();
        }

        function getActiveSapDiffFilteredList() {
            if (!sapDiffCurrentResult) return { sourceList: [], filtered: [] };
            let sourceList = [];
            if (currentDiffType === 'UNREG_ALL') {
                sourceList = sapDiffCurrentResult.unregisteredAll || [];
            } else if (currentDiffType === 'ORDER_FLOW') {
                sourceList = sapDiffCurrentResult.orderFlow || [];
            } else {
                sourceList = (diffGroupMode && Array.isArray(sapDiffCurrentResult.groupedChanges))
                    ? sapDiffCurrentResult.groupedChanges
                    : (sapDiffCurrentResult.changes || []);
            }
            const search = (document.getElementById('sap-diff-search')?.value || '').trim().toLowerCase();

            const filtered = sourceList.filter(c => {
                if (currentDiffPlant !== 'ALL' && c.plant !== currentDiffPlant) return false;
                const divSel = document.getElementById('diff-division-filter')?.value || 'ALL';
                const clsSel = document.getElementById('diff-class-filter')?.value || 'ALL';
                if (divSel !== 'ALL' && (c.division || '기타') !== divSel) return false;
                if (clsSel !== 'ALL' && (c.partClass || (c.isUnitA ? 'A급' : '기타')) !== clsSel) return false;
                if (currentDiffType === 'UNREG_DIFF') {
                    if (c.changeType === 'DELETED' || c.invManager) return false;
                } else if (currentDiffType === 'UNIT_A') {
                    if (!c.isUnitA) return false;
                } else if (currentDiffType !== 'ALL' && currentDiffType !== 'UNREG_ALL' && currentDiffType !== 'ORDER_FLOW') {
                    if (c.changeType !== currentDiffType) return false;
                }
                if (search) {
                    const invText = c.invManager ? c.invManager.toLowerCase() : '미등록';
                    const oldInvText = c.oldInvManager ? c.oldInvManager.toLowerCase() : '';
                    const match = (c.component && c.component.toLowerCase().includes(search)) ||
                                  (c.oldComponent && c.oldComponent.toLowerCase().includes(search)) ||
                                  (c.compDesc && c.compDesc.toLowerCase().includes(search)) ||
                                  (c.oldCompDesc && c.oldCompDesc.toLowerCase().includes(search)) ||
                                  invText.includes(search) ||
                                  oldInvText.includes(search) ||
                                  (c.soOrder && c.soOrder.toLowerCase().includes(search)) ||
                                  (c.order && c.order.toLowerCase().includes(search)) ||
                                  (c.serial && c.serial.toLowerCase().includes(search)) ||
                                  (c.material && c.material.toLowerCase().includes(search)) ||
                                  (c.matDesc && c.matDesc.toLowerCase().includes(search));
                    if (!match) return false;
                }
                return true;
            });
            return { sourceList, filtered };
        }

        async function copyUnregisteredPartsForSap() {
            if (!sapDiffCurrentResult) return;
            const { filtered } = getActiveSapDiffFilteredList();
            let targetItems = filtered.filter(c => c.changeType !== 'DELETED' && !c.invManager);
            let scopeLabel = '현재 필터 내 미등록';
            if (targetItems.length === 0 && Array.isArray(sapDiffCurrentResult.unregisteredAll)) {
                targetItems = sapDiffCurrentResult.unregisteredAll.filter(c => currentDiffPlant === 'ALL' || c.plant === currentDiffPlant);
                scopeLabel = '전체 초도/미등록';
            }
            const uniqueParts = Array.from(new Set(targetItems.map(c => c.component).filter(Boolean)));
            if (uniqueParts.length === 0) {
                alert('담당자(Inv.Manager)가 미등록된 품번이 없습니다.');
                return;
            }
            try {
                await navigator.clipboard.writeText(uniqueParts.join('\r\n'));
                if (typeof showToast === 'function') {
                    showToast(`📋 ${scopeLabel} 고유 품번 ${uniqueParts.length}개가 클립보드에 복사되었습니다! (SAP ZMMM5380 붙여넣기 가능)`);
                } else {
                    alert(`${scopeLabel} 고유 품번 ${uniqueParts.length}개가 클립보드에 복사되었습니다.`);
                }
            } catch (e) {
                alert('클립보드 복사 실패: ' + e.message);
            }
        }

        // 변동 내역이 수만 건일 때 한 번에 DOM을 만들면 브라우저가 멈추므로 300건씩 나눠 표시
        const SAP_DIFF_PAGE_SIZE = 300;
        let sapDiffRenderLimit = SAP_DIFF_PAGE_SIZE;
        let sapDiffRenderKey = '';

        function showMoreSapDiffRows(all) {
            sapDiffRenderLimit = all ? Infinity : sapDiffRenderLimit + SAP_DIFF_PAGE_SIZE * 2;
            renderSapDiffTable(true);
        }

        function renderSapDiffTable(keepLimit) {
            if (!sapDiffCurrentResult) return;
            const { sourceList, filtered: allFiltered } = getActiveSapDiffFilteredList();
            const renderKey = [currentDiffType, currentDiffPlant, diffGroupMode, document.getElementById('diff-division-filter')?.value, document.getElementById('diff-class-filter')?.value, (document.getElementById('sap-diff-search')?.value || ''), sapDiffCurrentResult.baseId, sapDiffCurrentResult.targetId, sourceList.length].join('|');
            if (!keepLimit || renderKey !== sapDiffRenderKey) {
                if (renderKey !== sapDiffRenderKey) sapDiffRenderLimit = SAP_DIFF_PAGE_SIZE;
                sapDiffRenderKey = renderKey;
            }
            const filtered = allFiltered.length > sapDiffRenderLimit ? allFiltered.slice(0, sapDiffRenderLimit) : allFiltered;

            const uniquePartsCount = new Set(allFiltered.map(c => c.component).filter(Boolean)).size;
            const shownNote = allFiltered.length > filtered.length ? ` · 화면 표시 ${filtered.length.toLocaleString()}건` : '';
            document.getElementById('diff-count-label').textContent = `${allFiltered.length.toLocaleString()}건 (고유 ${uniquePartsCount}품번) / 전체 ${sourceList.length.toLocaleString()}건${shownNote}`;

            const tbody = document.getElementById('sap-diff-tbody');
            if (filtered.length === 0) {
                if (sourceList.length === 0) {
                    tbody.innerHTML = `
                        <tr>
                            <td colspan="9" style="text-align: center; padding: 40px 20px; color: var(--text-secondary);">
                                <div style="font-size: 2rem; margin-bottom: 8px;">✨</div>
                                <div style="font-size: 0.95rem; font-weight: 600; color: var(--text-primary);">선택하신 두 동기화 시점 간에 하위 가공품(BOM) 소요량 변동(설변)이 없습니다.</div>
                                <div style="font-size: 0.78rem; color: var(--text-secondary); margin-top: 4px;">ERP 생산계획 및 부품 소요량이 이전과 동일하게 유지되고 있습니다.</div>
                            </td>
                        </tr>`;
                } else {
                    tbody.innerHTML = '<tr><td colspan="9" style="text-align: center; padding: 30px; color: var(--text-secondary);">선택하신 필터 조건에 일치하는 내역이 없습니다.</td></tr>';
                }
                return;
            }

            let html = '';
            let machineGroupIdx = 0;
            const getMachineKey = (item) => `${item.plant || ''}|${item.serial || item.order || item.soOrder || ''}`;

            filtered.forEach((c, idx) => {
                const prevItem = idx > 0 ? filtered[idx - 1] : null;
                const nextItem = idx < filtered.length - 1 ? filtered[idx + 1] : null;
                const curMachineKey = getMachineKey(c);
                if (prevItem && getMachineKey(prevItem) !== curMachineKey) {
                    machineGroupIdx++;
                }
                const isMachineLast = !nextItem || getMachineKey(nextItem) !== curMachineKey;
                const isMachineFirst = !prevItem || getMachineKey(prevItem) !== curMachineKey;

                const isUnreg = c.changeType !== 'DELETED' && !c.invManager;
                const bg = isUnreg
                    ? 'rgba(244, 63, 94, 0.06)'
                    : (c.changeType === 'REPLACED'
                        ? 'rgba(139, 92, 246, 0.05)'
                        : (machineGroupIdx % 2 === 0 ? 'var(--surface-color)' : 'var(--surface-hover)'));
                const bottomBorder = isMachineLast
                    ? '2px solid rgba(96, 165, 250, 0.45)'
                    : '1px solid var(--border-color)';

                let typeBadge = '';
                const isFlow = c.changeType === 'ORDER_NEW' || c.changeType === 'ORDER_REMOVED';
                if (c.changeType === 'ORDER_NEW') {
                    typeBadge = '<span style="background: rgba(14, 165, 233, 0.14); color: #0284c7; padding: 3px 9px; border-radius: 999px; font-weight: 800; font-size: 0.71rem; border: 1px solid rgba(14, 165, 233, 0.35);">📥 신규 오더</span>';
                } else if (c.changeType === 'ORDER_REMOVED') {
                    typeBadge = '<span style="background: rgba(100, 116, 139, 0.14); color: #64748b; padding: 3px 9px; border-radius: 999px; font-weight: 800; font-size: 0.71rem; border: 1px solid rgba(100, 116, 139, 0.35);">📤 오더 종료</span>';
                } else if (c.changeType === 'REPLACED') {
                    typeBadge = '<span style="background: rgba(139, 92, 246, 0.16); color: #8b5cf6; padding: 3px 9px; border-radius: 999px; font-weight: 800; font-size: 0.72rem; border: 1px solid rgba(139, 92, 246, 0.35);">🔄 품번변경</span>';
                } else if (c.changeType === 'UNREGISTERED_ALL') {
                    typeBadge = '<span style="background: rgba(244, 63, 94, 0.14); color: #f43f5e; padding: 3px 9px; border-radius: 999px; font-weight: 800; font-size: 0.71rem; border: 1px solid rgba(244, 63, 94, 0.35);">🚨 초도미등록</span>';
                } else if (c.changeType === 'NEW') {
                    typeBadge = '<span style="background: rgba(16, 185, 129, 0.14); color: #10b981; padding: 3px 9px; border-radius: 999px; font-weight: 700; font-size: 0.72rem; border: 1px solid rgba(16, 185, 129, 0.3);">🆕 신규투입</span>';
                } else if (c.changeType === 'DELETED') {
                    typeBadge = '<span style="background: rgba(239, 68, 68, 0.14); color: #ef4444; padding: 3px 9px; border-radius: 999px; font-weight: 700; font-size: 0.72rem; border: 1px solid rgba(239, 68, 68, 0.3);">❌ 삭제/제외</span>';
                } else {
                    typeBadge = '<span style="background: rgba(245, 158, 11, 0.14); color: #f59e0b; padding: 3px 9px; border-radius: 999px; font-weight: 700; font-size: 0.72rem; border: 1px solid rgba(245, 158, 11, 0.3);">⚠️ 수량변동</span>';
                }

                let sentBadge = '';
                if (c.previouslySentAt) {
                    const sd = new Date(c.previouslySentAt);
                    sentBadge = `<div style="margin-top: 3px;"><span style="background: rgba(148, 163, 184, 0.15); color: #94a3b8; border: 1px solid rgba(148, 163, 184, 0.35); padding: 1px 6px; border-radius: 4px; font-weight: 600; font-size: 0.68rem;">기발송 ${sd.getMonth() + 1}/${sd.getDate()}</span></div>`;
                } else if (c.previouslySentAt === null) {
                    sentBadge = `<div style="margin-top: 3px;"><span style="background: rgba(234, 179, 8, 0.15); color: #eab308; border: 1px solid rgba(234, 179, 8, 0.35); padding: 1px 6px; border-radius: 4px; font-weight: 700; font-size: 0.68rem;">NEW</span></div>`;
                }

                const divBadge = c.division && c.division !== '기타'
                    ? `<span style="display: inline-block; margin-left: 4px; padding: 0 5px; border-radius: 4px; font-size: 0.64rem; font-weight: 800; vertical-align: middle; ${c.division === 'MC' ? 'background: rgba(37, 99, 235, 0.14); color: #2563eb;' : 'background: rgba(5, 150, 105, 0.14); color: #059669;'}">${c.division}</span>`
                    : '';
                const plantText = c.plant === '1840'
                    ? `<div style="color: #2563eb; font-weight: 700;">1840 남산${divBadge}</div>`
                    : `<div style="color: #9333ea; font-weight: 700;">1842 성주${divBadge}</div>`;
                const monthSub = c.prodMonth
                    ? `<div style="font-size: 0.69rem; color: var(--text-secondary); margin-top: 2px;">${c.prodMonth}</div>`
                    : '';

                const serialLine = c.serial
                    ? `<div style="font-weight: ${isMachineFirst ? '700' : '600'}; color: var(--text-primary); font-variant-numeric: tabular-nums; letter-spacing: 0; font-size: 0.82rem;">${c.serial}</div>`
                    : '<div style="color: var(--text-secondary); font-size: 0.76rem;">호기 미지정</div>';
                const soOrOrderLine = (c.soOrder && c.soOrder !== '0' && c.soOrder !== '-')
                    ? `<div style="font-size: 0.72rem; color: var(--text-secondary); font-variant-numeric: tabular-nums; letter-spacing: 0; margin-top: 2px;">S/O: ${c.soOrder}</div>`
                    : (c.order ? `<div style="font-size: 0.72rem; color: var(--text-secondary); font-variant-numeric: tabular-nums; letter-spacing: 0; margin-top: 2px;">오더: ${c.order}</div>` : '');

                const matMain = c.matDesc || c.material || '-';
                const matSub = (c.material && c.material !== 'SEMI' && c.matDesc)
                    ? `<div style="font-size: 0.71rem; color: var(--text-secondary); margin-top: 2px;">${c.material}</div>`
                    : '';

                // 자재 구분 배지: A급(창고관리자 PS/PZ) / 유니트(MRP Controller P03) / 가공품(P04)
                const clsStyle = {
                    'A급': 'background: rgba(245, 158, 11, 0.16); color: #d97706; border: 1px solid rgba(245, 158, 11, 0.4);',
                    '유니트': 'background: rgba(139, 92, 246, 0.14); color: #7c3aed; border: 1px solid rgba(139, 92, 246, 0.35);',
                    '가공품': 'background: rgba(100, 116, 139, 0.12); color: #475569; border: 1px solid rgba(100, 116, 139, 0.3);',
                    '기타': 'background: rgba(234, 88, 12, 0.10); color: #c2410c; border: 1px dashed rgba(234, 88, 12, 0.45);'
                };
                const cls = c.partClass || (c.isUnitA ? 'A급' : '');
                const unitABadge = cls && clsStyle[cls]
                    ? `<span title="${cls === 'A급' ? `창고관리자 ${c.wareCtrl || 'PS/PZ'} · A급 유니트 (남산 자체 라인)` : (cls === '유니트' ? 'MRP Controller P03' : (cls === '가공품' ? 'MRP Controller P04' : `MRP Controller ${c.mrpCtrl || '-'} · 창고관리자 ${c.wareCtrl || '-'}`))}" style="display: inline-block; ${clsStyle[cls]} padding: 1px 6px; border-radius: 4px; font-weight: 800; font-size: 0.66rem; margin-right: 5px; vertical-align: middle;">${cls === 'A급' ? `⭐ A급 ${c.wareCtrl || ''}` : cls}</span>`
                    : '';

                let compCodeHtml = '';
                let compDescHtml = '';
                if (isFlow) {
                    compCodeHtml = `<span style="font-weight: 700; font-size: 0.82rem; color: var(--text-primary);">${c.component || ''}</span>`;
                    compDescHtml = `<span style="font-size: 0.78rem; color: var(--text-secondary);">${c.compDesc || ''}</span>`;
                } else if (c.changeType === 'REPLACED') {
                    compCodeHtml = `
                        <div style="color: #ef4444; text-decoration: line-through; font-size: 0.75rem; opacity: 0.85; font-variant-numeric: tabular-nums; letter-spacing: 0;">${c.oldComponent || ''}</div>
                        <div style="display: flex; align-items: center; gap: 5px; margin-top: 3px;">
                            <span style="color: #8b5cf6; font-weight: 800;">➔</span>
                            <span style="color: #10b981; font-weight: 700; background: rgba(16,185,129,0.12); padding: 2px 7px; border-radius: 5px; font-size: 0.82rem; font-variant-numeric: tabular-nums; letter-spacing: 0;">${c.component || ''}</span>
                        </div>`;
                    if (c.oldCompDesc && c.oldCompDesc !== c.compDesc) {
                        compDescHtml = `
                            <div style="font-weight: 600; color: var(--text-primary); font-size: 0.82rem;">${c.compDesc || ''}</div>
                            <div style="font-size: 0.72rem; color: var(--text-secondary); margin-top: 2px;">이전 품명: ${c.oldCompDesc}</div>`;
                    } else {
                        compDescHtml = `<div style="font-weight: 600; color: var(--text-primary); font-size: 0.82rem;">${c.compDesc || ''}</div>`;
                    }
                } else if (c.changeType === 'DELETED') {
                    compCodeHtml = `<span style="color: #ef4444; font-weight: 700; text-decoration: line-through; font-size: 0.82rem; font-variant-numeric: tabular-nums; letter-spacing: 0;">${c.component || ''}</span>`;
                    compDescHtml = `<span style="font-size: 0.82rem;">${c.compDesc || ''}</span>`;
                } else {
                    compCodeHtml = `<span style="color: var(--accent-color); font-weight: 700; font-size: 0.82rem; font-variant-numeric: tabular-nums; letter-spacing: 0;">${c.component || ''}</span>`;
                    compDescHtml = `<span style="font-weight: 600; font-size: 0.82rem;">${c.compDesc || ''}</span>`;
                }

                let invMgrHtml = '';
                if (isFlow) {
                    invMgrHtml = c.unregisteredCount
                        ? `<span style="font-size: 0.72rem; color: #f43f5e; font-weight: 700;">미등록 ${c.unregisteredCount}종</span>`
                        : '<span style="color: var(--text-secondary); font-size: 0.72rem;">-</span>';
                } else if (c.invManager) {
                    invMgrHtml = `<span style="background: rgba(59, 130, 246, 0.12); color: var(--accent-color); padding: 3px 8px; border-radius: 6px; font-weight: 700; font-size: 0.73rem;">${c.invManager}</span>`;
                    if (c.changeType === 'REPLACED' && c.oldInvManager && c.oldInvManager !== c.invManager) {
                        invMgrHtml += `<div style="font-size: 0.67rem; color: var(--text-secondary); margin-top: 3px;">이전: ${c.oldInvManager}</div>`;
                    }
                } else if (c.changeType === 'DELETED') {
                    invMgrHtml = `<span style="color: var(--text-secondary); font-size: 0.72rem;">${c.oldInvManager || '-'}</span>`;
                } else {
                    invMgrHtml = '<span style="background: rgba(244, 63, 94, 0.16); color: #f43f5e; padding: 3px 8px; border-radius: 6px; font-weight: 800; font-size: 0.72rem; border: 1px solid rgba(244, 63, 94, 0.35);">🚨 미등록</span>';
                    if (c.oldInvManager) {
                        invMgrHtml += `<div style="font-size: 0.68rem; color: #f59e0b; font-weight: 600; margin-top: 3px;">이전담당: ${c.oldInvManager}</div>`;
                    }
                }

                const diffVal = Number(c.diffQty);
                const unitStr = c.unit ? ` ${c.unit}` : '';
                let qtyBadgeHtml = '';
                if (c.changeType === 'REPLACED' && diffVal === 0) {
                    qtyBadgeHtml = '<div style="color: #8b5cf6; font-weight: 700; font-size: 0.7rem; margin-top: 2px;">1:1 교체</div>';
                } else if (c.changeType !== 'UNREGISTERED_ALL') {
                    const diffColor = diffVal > 0 ? '#10b981' : '#ef4444';
                    const diffPrefix = diffVal > 0 ? '+' : '';
                    qtyBadgeHtml = `<div style="color: ${diffColor}; font-weight: 700; font-size: 0.72rem; margin-top: 2px;">${diffPrefix}${diffVal.toLocaleString()}${unitStr}</div>`;
                }

                html += `<tr style="background: ${bg}; border-bottom: ${bottomBorder}; font-size: 0.78rem; transition: background 0.15s;">
                    <td style="padding: 10px 8px; text-align: center; color: var(--text-secondary);">${idx + 1}</td>
                    <td style="padding: 10px 8px; text-align: center;">${typeBadge}${sentBadge}</td>
                    <td style="padding: 10px 8px; text-align: center;">${plantText}${monthSub}</td>
                    <td style="padding: 10px 10px;">${serialLine}${soOrOrderLine}</td>
                    <td style="padding: 10px 10px;" title="${c.matDesc || ''}">
                        <div style="font-weight: 600; color: var(--text-primary); max-width: 175px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">${matMain}</div>
                        ${matSub}
                    </td>
                    <td style="padding: 10px 10px;">${compCodeHtml}</td>
                    <td style="padding: 10px 10px; color: var(--text-primary);" title="${c.oldCompDesc && c.oldCompDesc !== c.compDesc ? `${c.oldCompDesc} ➔ ${c.compDesc}` : (c.compDesc || '')}">${unitABadge}${compDescHtml}</td>
                    <td style="padding: 10px 10px; text-align: center; white-space: nowrap;">${invMgrHtml}</td>
                    <td style="padding: 10px 12px; text-align: right; white-space: nowrap;">
                        ${isFlow
                            ? `<div style="color: var(--text-secondary); font-size: 0.76rem;">부품 <b style="color: var(--text-primary);">${Number(c.partCount || 0).toLocaleString()}</b>종</div>`
                            : `<div style="color: var(--text-primary);"><span style="color: var(--text-secondary);">${Number(c.oldQty).toLocaleString()}</span> ➔ <b>${Number(c.newQty).toLocaleString()}</b><span style="font-size: 0.7rem; color: var(--text-secondary);">${unitStr}</span></div>
                        ${qtyBadgeHtml}`}
                    </td>
                </tr>`;
            });
            if (allFiltered.length > filtered.length) {
                const remain = allFiltered.length - filtered.length;
                html += `<tr><td colspan="9" style="text-align: center; padding: 14px; background: var(--surface-hover);">
                    <span style="font-size: 0.78rem; color: var(--text-secondary); margin-right: 10px;">${filtered.length.toLocaleString()}건 표시 중 · 나머지 ${remain.toLocaleString()}건 (엑셀 다운로드에는 전체 포함)</span>
                    <button onclick="showMoreSapDiffRows(false)" style="padding: 0.3rem 0.8rem; border-radius: 6px; border: 1px solid var(--border-color); background: var(--surface-color); color: var(--text-primary); font-weight: 600; cursor: pointer; margin-right: 6px;">더 보기 (+${Math.min(remain, SAP_DIFF_PAGE_SIZE * 2).toLocaleString()})</button>
                    ${remain <= 5000 ? `<button onclick="showMoreSapDiffRows(true)" style="padding: 0.3rem 0.8rem; border-radius: 6px; border: 1px solid var(--border-color); background: transparent; color: var(--text-secondary); font-weight: 600; cursor: pointer;">전체 보기</button>` : ''}
                </td></tr>`;
            }
            tbody.innerHTML = html;
        }

        async function exportSapDiffToExcel() {
            if (!sapDiffCurrentResult) {
                alert('다운로드할 변동 내역이 없습니다.');
                return;
            }
            const { filtered, sourceList } = getActiveSapDiffFilteredList();
            const exportList = filtered.length > 0 ? filtered : sourceList;
            if (exportList.length === 0) {
                alert('다운로드할 변동 내역이 없습니다.');
                return;
            }
            try {
                const btn = document.getElementById('diff-excel-btn');
                if (btn) btn.disabled = true;
                const res = await fetch('/api/sap-diff/export-excel', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({
                        changes: exportList,
                        baseTitle: sapDiffCurrentResult.baseTitle,
                        targetTitle: sapDiffCurrentResult.targetTitle
                    })
                });
                if (!res.ok) throw new Error(await res.text());
                const blob = await res.blob();
                const url = window.URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                const d = new Date().toISOString().slice(0,10).replace(/-/g,'');
                a.download = `ERP_설변_가공품변동_${d}.xlsx`;
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                window.URL.revokeObjectURL(url);
            } catch (e) {
                alert('엑셀 다운로드 실패: ' + e.message);
            } finally {
                const btn = document.getElementById('diff-excel-btn');
                if (btn) btn.disabled = false;
            }
        }

        let sapPreviewData = null;
        let currentSapTab = '1840';

        async function openSapPreviewModal() {
            const overlay = document.getElementById('sap-preview-overlay');
            if (overlay) overlay.style.display = 'flex';
            
            document.getElementById('sap-prev-rows').textContent = '로딩 중...';
            document.getElementById('sap-prev-size').textContent = '-';
            document.getElementById('sap-prev-mtime').textContent = '-';
            document.getElementById('sap-preview-thead').innerHTML = '<tr><th style="padding: 10px;">불러오는 중...</th></tr>';
            document.getElementById('sap-preview-tbody').innerHTML = '';

            try {
                const res = await fetch('/api/sap-preview');
                const data = await res.json();
                if (data.success) {
                    sapPreviewData = data.data;
                    switchSapPreviewTab(currentSapTab || '1840');
                } else {
                    alert('미리보기 로드 실패: ' + data.error);
                }
            } catch (e) {
                alert('서버 연결 실패: ' + e.message);
            }
        }

        function closeSapPreviewModal() {
            const overlay = document.getElementById('sap-preview-overlay');
            if (overlay) overlay.style.display = 'none';
        }

        function switchSapPreviewTab(tabKey) {
            currentSapTab = tabKey;
            
            const tabs = ['1840', 'comp_1840', '1842', 'comp_1842'];
            tabs.forEach(k => {
                const btn = document.getElementById(`tab-btn-${k}`);
                if (!btn) return;
                if (k === tabKey) {
                    btn.style.background = 'var(--accent-color)';
                    btn.style.color = '#ffffff';
                    btn.style.border = 'none';
                } else {
                    btn.style.background = 'transparent';
                    btn.style.color = 'var(--text-secondary)';
                    btn.style.border = '1px solid var(--border-color)';
                }
            });

            if (!sapPreviewData || !sapPreviewData[tabKey]) return;
            const info = sapPreviewData[tabKey];

            if (!info.exists) {
                document.getElementById('sap-prev-rows').textContent = '미수집';
                document.getElementById('sap-prev-size').textContent = '-';
                document.getElementById('sap-prev-mtime').textContent = '-';
                document.getElementById('sap-prev-download-link').style.display = 'none';
                document.getElementById('sap-preview-thead').innerHTML = '<tr><th style="padding: 12px; color: #f87171;">파일이 존재하지 않습니다. 먼저 동기화를 실행해 주세요.</th></tr>';
                document.getElementById('sap-preview-tbody').innerHTML = '';
                return;
            }

            document.getElementById('sap-prev-rows').textContent = `${Number(info.totalRows).toLocaleString()}건`;
            document.getElementById('sap-prev-size').textContent = info.size;
            document.getElementById('sap-prev-mtime').textContent = new Date(info.mtime).toLocaleString('ko-KR', {
                month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit', hour12: false
            });

            const dlLink = document.getElementById('sap-prev-download-link');
            dlLink.style.display = 'inline-flex';
            dlLink.href = `/api/download-sap/${encodeURIComponent(info.file)}`;
            dlLink.download = info.file;

            // Render table header
            const thead = document.getElementById('sap-preview-thead');
            let headerHtml = '<tr><th style="padding: 6px 10px; background: #1e293b; color: #94a3b8; border: 1px solid var(--border-color); text-align: center; width: 45px;">No.</th>';
            info.headers.forEach(h => {
                headerHtml += `<th style="padding: 6px 10px; background: #1e293b; color: #e2e8f0; border: 1px solid var(--border-color); white-space: nowrap;">${h}</th>`;
            });
            headerHtml += '</tr>';
            thead.innerHTML = headerHtml;

            // Render table body
            const tbody = document.getElementById('sap-preview-tbody');
            if (!info.sampleRows || info.sampleRows.length === 0) {
                tbody.innerHTML = '<tr><td colspan="' + (info.headers.length + 1) + '" style="padding: 20px; text-align: center; color: var(--text-secondary);">표시할 행 데이터가 없습니다.</td></tr>';
                return;
            }

            let bodyHtml = '';
            info.sampleRows.forEach((row, idx) => {
                const bg = idx % 2 === 0 ? 'rgba(255,255,255,0.02)' : 'transparent';
                bodyHtml += `<tr style="background: ${bg}; border-bottom: 1px solid var(--border-color); font-size: 0.76rem;">`;
                bodyHtml += `<td style="padding: 5px 10px; text-align: center; color: var(--text-secondary); border-right: 1px solid var(--border-color);">${idx + 1}</td>`;
                info.headers.forEach((_, colIdx) => {
                    const val = row[colIdx] !== undefined ? row[colIdx] : '';
                    bodyHtml += `<td style="padding: 5px 10px; white-space: nowrap; border-right: 1px solid var(--border-color); color: var(--text-primary); font-variant-numeric: tabular-nums;">${val}</td>`;
                });
                bodyHtml += '</tr>';
            });
            tbody.innerHTML = bodyHtml;
        }

        function handleDrop(event) {
            event.preventDefault();
            document.getElementById('drop-zone').style.background = 'rgba(59,130,246,0.05)';
            if (!currentAuth.isAdmin) {
                alert('사내 조회 모드에서는 서버에 저장된 MPS 계획을 선택하여 확인하실 수 있습니다.\n\n(신규 엑셀 파일 등록 및 ERP 동기화는 관리자 전용 기능입니다. 우측 [서버 저장된 파일 목록]에서 원하는 계획을 클릭해 주세요.)');
                return;
            }
            const file = event.dataTransfer.files[0];
            if (file) handleFileSelect(file);
        }

        function handleFileSelect(file) {
            if (!file || !file.name.match(/\.xlsx?$/i)) {
                alert('.xlsx 또는 .xls 파일만 선택해 주세요.');
                return;
            }
            selectedXlsxFile = file;
            selectedSavedFile = null; // 서버 저장 파일 선택 해제
            
            document.getElementById('file-name-display').textContent = `✅ ${file.name} (${(file.size/1024/1024).toFixed(1)}MB)`;
            document.getElementById('file-name-display').style.color = 'var(--accent-color)';
            
            const dropZone = document.getElementById('drop-zone');
            dropZone.style.background = 'rgba(59,130,246,0.05)';
            dropZone.style.borderColor = 'var(--accent-color)';
            
            extractBtn.disabled = false;
            extractBtn.style.opacity = '1';
            const span = extractBtn.querySelector('span');
            if (span) span.textContent = '🚀 선택된 파일 분석 시작';
            
            // 서버 파일 목록 하이라이트 해제
            renderSavedFilesList();
        }

        // getMatchKey(): 서버와 공용인 /match_key.js 에서 제공 (window.getMatchKey)

        // 기종명 키워드를 분석하여 그룹을 유추하는 지능형 분류 함수
        function getPatternGroup(p) {
            const up = (p || '').toString().toUpperCase();
            if (up.includes('VCF') || up.includes('VF8')) return '17. VCF 850 Series';
            if (up.includes('VTR')) return '33. VTR Series';
            if (up.includes('VT') || up.includes('VTL')) return '30. PV/VT Series';
            if (up.includes('MYNX') || up.includes('M65') || up.includes('M75')) return '12. MYNX Series';
            if (up.includes('DEM')) return '13-3. DEM4000';
            if (up.includes('DNM') && up.includes('5AX')) return '10. DNM 5AX Series';
            if (up.includes('DNM')) return '13. DNM Series';
            if (up.includes('DVF')) return '11. DVF Series';
            if (up.includes('SMX')) return '21. SMX Series';
            if (up.includes('DC325') || up.startsWith('DC')) return '35. DC Series';
            // 확장된 PUMA & LYNX 분류
            if (up.includes('P410')) return '25. P4100 Series';
            if (up.includes('P510')) return '25. P5100 Series';
            if (up.includes('PUMA')) return 'PUMA Series';
            if (up.includes('L210') || up.includes('LYNX')) return '20. LYNX Series';
            // 추가 소형/복합기 라인업
            if (up.includes('ST')) return '19. ST Series';
            if (up.includes('DST')) return '18. DST Series';
            if (up.includes('XG')) return 'XG Series';
            return '';
        }

        // 품명(Full Name)에서 핵심 기종명만 추출하는 함수
        function getCleanModel(p) {
            if (!p) return '';
            let s = p.toString().split('-')[0].trim();
            // 괄호 및 옵션 제거
            s = s.replace(/\(.*\)/g, '').split(' ')[0];
            return s;
        }


        // MPS 시트 원시 코드 → 정식 명칭 변환 (보조 수단)
        const mpsSiteMap = {
            "1840":"01. 남산", "1841":"01. 남산", "1":"01. 남산", "10":"01. 남산(보조)",
            "1842":"02. 성주", "2":"02. 성주",
            "1848":"03. 창원", "3":"03. 창원",
            "4":"04. 성우", "5":"05. 세양", "6":"06. 원진",
            "7":"07. 휴텍", "07":"07. 휴텍", "08":"08. 서진", "09":"09. 서진", "11":"11. 대영"
        };
        const mpsGroupMap = {};
        let realSiteLookup = {}; // 보조 매핑 데이터용

        async function startExtraction() {
            if (!selectedXlsxFile && !selectedSavedFile) {
                document.getElementById('file-input').click();
                return;
            }

            extractBtn.disabled = true;
            const span = extractBtn.querySelector('span');
            if (span) span.textContent = '📡 분석 중...';
            processingText.style.display = 'block';
            loader.style.display = 'block';

            try {
                processingText.innerHTML = '🚀 서버에서 데이터 분석 중... (메모리 보호 모드)';
                
                // 수동 매핑 규칙 전달
                const rules = {
                    siteMaster: manualSiteMap,
                    realSiteLookup: realSiteLookup
                };

                let response;
                let currentFilename = '';
                
                if (selectedXlsxFile) {
                    currentFilename = selectedXlsxFile.name;
                    const formData = new FormData();
                    formData.append('file', selectedXlsxFile);
                    formData.append('rules', JSON.stringify(rules));
                    
                    console.log('[Upload] Sending file to server...', selectedXlsxFile.name);
                    response = await fetch('/api/extract-live', {
                        method: 'POST',
                        headers: getAdminHeaders(),
                        body: formData
                    });
                } else {
                    currentFilename = selectedSavedFile;
                    console.log('[Saved Load] Fetching from server...', selectedSavedFile);
                    response = await fetch('/api/extract-saved', {
                        method: 'POST',
                        headers: {
                            'Content-Type': 'application/json'
                        },
                        body: JSON.stringify({
                            filename: selectedSavedFile,
                            rules: rules
                        })
                    });
                }

                if (!response.ok) {
                    const errorText = await response.text();
                    let errorMsg = `서버 오류 (${response.status})`;
                    try {
                        const errorJson = JSON.parse(errorText);
                        errorMsg = errorJson.error || errorMsg;
                    } catch (e) {
                        errorMsg = errorText || errorMsg;
                    }
                    throw new Error(errorMsg);
                }

                const result = await response.json();
                console.log('[Upload] Response received:', result);
                
                // 성공한 파일명을 최신 사용 파일로 기록 및 갱신
                localStorage.setItem('lastMpsFilename', currentFilename);
                fetchSavedMpsFiles();
                
                originalRawData = JSON.parse(JSON.stringify(result.finalResults || []));
                originalUnusedData = (result.unusedData || []).map(row => ({ ...row, isUnmapped: true }));

                rawData = JSON.parse(JSON.stringify(originalRawData));
                unusedData = JSON.parse(JSON.stringify(originalUnusedData));

                // 만약 서버에서 로드되었거나 사용자가 등록한 SAP 데이터가 있으면 자동으로 결합 수행
                const hasSap = (sapData['1842'] && sapData['1842'].length > 0) || (sapData['1840'] && sapData['1840'].length > 0);
                if (hasSap) {
                    console.log('[Auto-Join] Automatically joining SAP details...');
                    const joined = performSapJoin(originalRawData, originalUnusedData, sapData);
                    rawData = joined.rawData;
                    unusedData = joined.unusedData;
                }
                window.masterPlanPool = result.masterPlanPool || []; // 전체 계획 데이터
                window.masterPlan = result.masterPlan || null; 
                window.masterModels = result.masterModelsByGroup || null;
                headers = ['Site', 'Model', 'RPM', 'Month', 'Code', 'Product'];



                actionArea.style.marginTop = '0';
                actionArea.style.padding = '1.5rem';
                tabSystem.style.display = 'flex';
                controls.classList.add('active');
                stats.classList.add('active');
                tableContainer.classList.add('active');
                
                populateFilters();
                applyFilters();
                


                // SAP 결합 섹션 표시
                document.getElementById('sap-join-section').style.display = 'flex';
                checkJoinReady();

            } catch (err) {
                const isFetchFailed = err.message && (err.message.includes('Failed to fetch') || err.message.includes('NetworkError'));
                if (isFetchFailed) {
                    if (typeof updateServerStatusBadge === 'function') updateServerStatusBadge(false);
                    alert('서버와의 연결이 원활하지 않습니다.\n\n대시보드 서버(Port 8890)가 실행 중인지 확인해주세요.\n바탕화면의 [MPS 대시보드 실행] 또는 [1.배경실행_대시보드.bat]을 실행하시면 즉시 재연결됩니다.');
                } else {
                    alert('서버 분석 오류: ' + err.message);
                }
                console.error(err);
                extractBtn.disabled = false;
                const span = extractBtn.querySelector('span');
                if (span) span.textContent = '🚀 다시 분석 시도';
            } finally {
                processingText.style.display = 'none';
                loader.style.display = 'none';
                extractBtn.disabled = false;
                const span = extractBtn.querySelector('span');
                if (span) span.textContent = '🚀 선택된 파일 분석 시작';
            }
        }



        window.addEventListener('DOMContentLoaded', () => {
            extractBtn.disabled = true;
            loadSiteMaster(); // 초기 사이트 마스터 맵 로드
            loadSavedSapFiles(); // 서버에 저장된 SAP 데이터 로드
        });


        function populateFilters() {
            const sitesSet = new Set();
            const groupsSet = new Set();
            const monthsSet = new Set();

            let activeData;
            if (window.compareMode) {
                activeData = [...window.compareRawA, ...window.compareRawB];
            } else {
                activeData = [...rawData, ...unusedData];
            }

            activeData.forEach(row => {
                if (row['Site']) sitesSet.add(row['Site']);
                if (row['Month']) monthsSet.add(row['Month']);
                if (row['Group']) groupsSet.add(row['Group']);
            });

            const sortedSites = Array.from(sitesSet).sort();
            const sortedGroups = Array.from(groupsSet).sort();
            const sortedMonths = sortMonthsChronologically(Array.from(monthsSet));

            const sitesChanged = JSON.stringify(sortedSites) !== JSON.stringify(activeFilters.sites);
            const groupsChanged = JSON.stringify(sortedGroups) !== JSON.stringify(activeFilters.groups);
            const monthsChanged = JSON.stringify(sortedMonths) !== JSON.stringify(activeFilters.months);

            if (sitesChanged) {
                activeFilters.sites = sortedSites;
                activeFilters.selectedSites = [...sortedSites];
                lastSelectedSites = [];
            }
            if (monthsChanged) {
                activeFilters.months = sortedMonths;
                activeFilters.selectedMonths = [...sortedMonths];
            }

            // Always reset division and shift filters to select all when populating new data
            activeFilters.divisions = ['TC', 'MC'];
            activeFilters.selectedDivisions = ['TC', 'MC'];
            activeFilters.shifts = ['1직', '2직', '3직', '4직', '5직'];
            activeFilters.selectedShifts = ['1직', '2직', '3직', '4직', '5직'];
            lastSelectedDivisions = ['TC', 'MC'];
            lastSelectedGroups = [];

            renderMultiselectOptions('site', activeFilters.sites);
            renderMultiselectOptions('month', activeFilters.months);
            renderMultiselectOptions('division', activeFilters.divisions);
            renderMultiselectOptions('shift', activeFilters.shifts);

            updateShiftOptions();
            updateGroupOptions();
        }

        function updateShiftOptions() {
            let availableShifts = ['1직', '2직', '3직', '4직', '5직'];
            if (!activeFilters.selectedDivisions.includes('TC') || (activeFilters.selectedDivisions.length === 1 && activeFilters.selectedDivisions.includes('MC'))) {
                availableShifts = ['1직', '2직', '3직', '4직'];
            }
            activeFilters.shifts = availableShifts;
            activeFilters.selectedShifts = activeFilters.selectedShifts.filter(s => availableShifts.includes(s));
            if (activeFilters.selectedShifts.length === 0) {
                activeFilters.selectedShifts = [...availableShifts];
            }
            renderMultiselectOptions('shift', activeFilters.shifts);
        }

        function updateGroupOptions() {
            let activeData;
            if (window.compareMode) {
                activeData = [...window.compareRawA, ...window.compareRawB];
            } else {
                activeData = [...rawData, ...unusedData];
            }

            const addedSites = activeFilters.selectedSites.filter(s => !lastSelectedSites.includes(s));
            const removedSites = lastSelectedSites.filter(s => !activeFilters.selectedSites.includes(s));
            const addedDivisions = activeFilters.selectedDivisions.filter(d => !lastSelectedDivisions.includes(d));
            const removedDivisions = lastSelectedDivisions.filter(d => !activeFilters.selectedDivisions.includes(d));

            const groupToSitesMap = {};
            activeData.forEach(row => {
                const group = row['Group'];
                const site = row['Site'] || '';
                if (group) {
                    if (!groupToSitesMap[group]) {
                        groupToSitesMap[group] = new Set();
                    }
                    groupToSitesMap[group].add(site);
                }
            });

            const validGroups = new Set();
            activeData.forEach(row => {
                const site = row['Site'] || '';
                const group = row['Group'];
                if (group) {
                    const div = getDivision(group);
                    if (isSiteMatch(site, activeFilters.selectedSites, activeFilters.sites) && activeFilters.selectedDivisions.includes(div)) {
                        validGroups.add(group);
                    }
                }
            });
            const sortedGroups = Array.from(validGroups).sort();

            if (lastSelectedSites.length > 0 || lastSelectedDivisions.length > 0) {
                if (removedSites.length > 0 || removedDivisions.length > 0) {
                    activeFilters.selectedGroups = activeFilters.selectedGroups.filter(g => {
                        const div = getDivision(g);
                        if (!activeFilters.selectedDivisions.includes(div)) return false;
                        
                        const sitesForGroup = groupToSitesMap[g];
                        if (!sitesForGroup) return false;
                        return Array.from(sitesForGroup).some(s => isSiteMatch(s, activeFilters.selectedSites, activeFilters.sites));
                    });
                }

                if (addedDivisions.length > 0) {
                    activeData.forEach(row => {
                        const site = row['Site'] || '';
                        const group = row['Group'];
                        if (group) {
                            const div = getDivision(group);
                            if (addedDivisions.includes(div) && isSiteMatch(site, activeFilters.selectedSites, activeFilters.sites)) {
                                if (!activeFilters.selectedGroups.includes(group)) {
                                    activeFilters.selectedGroups.push(group);
                                }
                            }
                        }
                    });
                }

                if (addedSites.length > 0) {
                    activeData.forEach(row => {
                        const site = row['Site'] || '';
                        const group = row['Group'];
                        if (group) {
                            const div = getDivision(group);
                            if (isSiteMatch(site, addedSites, activeFilters.sites) && activeFilters.selectedDivisions.includes(div)) {
                                if (!activeFilters.selectedGroups.includes(group)) {
                                    activeFilters.selectedGroups.push(group);
                                }
                            }
                        }
                    });
                }
            } else {
                activeFilters.selectedGroups = [...sortedGroups];
            }

            activeFilters.selectedGroups = activeFilters.selectedGroups.filter(g => sortedGroups.includes(g));
            if (activeFilters.selectedGroups.length === 0 && sortedGroups.length > 0) {
                activeFilters.selectedGroups = [...sortedGroups];
            }

            activeFilters.groups = sortedGroups;
            lastSelectedSites = [...activeFilters.selectedSites];
            lastSelectedDivisions = [...activeFilters.selectedDivisions];

            renderMultiselectOptions('group', activeFilters.groups);
            updateModelOptions();
        }

        function updateModelOptions() {
            let activeData;
            if (window.compareMode) {
                activeData = [...window.compareRawA, ...window.compareRawB];
            } else {
                activeData = [...rawData, ...unusedData];
            }

            const validModels = new Set();
            activeData.forEach(row => {
                const site = row['Site'] || '';
                const group = row['Group'];
                const div = getDivision(group);
                const model = row['Model'] || row['UnmappedModel'] || '';
                if (model) {
                    if (isSiteMatch(site, activeFilters.selectedSites, activeFilters.sites) && 
                        activeFilters.selectedDivisions.includes(div) && 
                        activeFilters.selectedGroups.includes(group)) {
                        validModels.add(model);
                    }
                }
            });
            const sortedModels = Array.from(validModels).sort();

            const groupsChanged = JSON.stringify(activeFilters.selectedGroups) !== JSON.stringify(lastSelectedGroups);
            
            if (groupsChanged || lastSelectedGroups.length === 0) {
                activeFilters.selectedModels = [...sortedModels];
            } else {
                activeFilters.selectedModels = activeFilters.selectedModels.filter(m => sortedModels.includes(m));
            }
            if (activeFilters.selectedModels.length === 0 && sortedModels.length > 0) {
                activeFilters.selectedModels = [...sortedModels];
            }

            activeFilters.models = sortedModels;
            lastSelectedGroups = [...activeFilters.selectedGroups];

            renderMultiselectOptions('model', activeFilters.models);
        }

        function renderMultiselectOptions(type, items) {
            const optionsContainer = document.getElementById(`${type}-options`);
            const trigger = document.getElementById(`${type}-trigger`);
            if (!optionsContainer || !trigger) return;

            optionsContainer.innerHTML = '';

            // 1. "전체 선택" checkbox
            const allLabel = document.createElement('label');
            allLabel.className = 'multiselect-option all-option';
            
            const allCheckbox = document.createElement('input');
            allCheckbox.type = 'checkbox';
            allCheckbox.id = `${type}-select-all`;
            
            const selectedList = type === 'site' ? activeFilters.selectedSites : (type === 'group' ? activeFilters.selectedGroups : (type === 'division' ? activeFilters.selectedDivisions : (type === 'shift' ? activeFilters.selectedShifts : (type === 'model' ? activeFilters.selectedModels : activeFilters.selectedMonths))));
            const isAllSelected = items.length > 0 && items.every(item => selectedList.includes(item));
            allCheckbox.checked = isAllSelected;
            
            const allSpan = document.createElement('span');
            allSpan.textContent = '전체 선택';
            
            allLabel.appendChild(allCheckbox);
            allLabel.appendChild(allSpan);
            optionsContainer.appendChild(allLabel);

            // 2. Individual options
            items.forEach(item => {
                const label = document.createElement('label');
                label.className = 'multiselect-option';
                
                const checkbox = document.createElement('input');
                checkbox.type = 'checkbox';
                checkbox.value = item;
                checkbox.checked = selectedList.includes(item);
                
                const span = document.createElement('span');
                span.textContent = item;
                
                label.appendChild(checkbox);
                label.appendChild(span);
                optionsContainer.appendChild(label);

                checkbox.addEventListener('change', () => {
                    const isChecked = checkbox.checked;
                    let currentList = type === 'site' ? activeFilters.selectedSites : (type === 'group' ? activeFilters.selectedGroups : (type === 'division' ? activeFilters.selectedDivisions : (type === 'shift' ? activeFilters.selectedShifts : (type === 'model' ? activeFilters.selectedModels : activeFilters.selectedMonths))));
                    
                    if (isChecked) {
                        if (!currentList.includes(item)) currentList.push(item);
                    } else {
                        const idx = currentList.indexOf(item);
                        if (idx !== -1) currentList.splice(idx, 1);
                    }
                    
                    allCheckbox.checked = items.every(i => currentList.includes(i));
                    updateTriggerText(type);

                    if (type === 'site' || type === 'division') {
                        if (type === 'division') updateShiftOptions();
                        updateGroupOptions();
                    } else if (type === 'group') {
                        updateModelOptions();
                    }

                    runWithLoading(() => {
                        applyFilters();
                    }, '필터 조건 적용 중...');
                });
            });

            // Select All toggler
            allCheckbox.addEventListener('change', () => {
                const isChecked = allCheckbox.checked;
                let currentList = type === 'site' ? activeFilters.selectedSites : (type === 'group' ? activeFilters.selectedGroups : (type === 'division' ? activeFilters.selectedDivisions : (type === 'shift' ? activeFilters.selectedShifts : (type === 'model' ? activeFilters.selectedModels : activeFilters.selectedMonths))));
                
                currentList.length = 0;
                if (isChecked) {
                    items.forEach(i => currentList.push(i));
                }
                
                optionsContainer.querySelectorAll('input[type="checkbox"]').forEach(cb => {
                    if (cb !== allCheckbox) {
                        cb.checked = isChecked;
                    }
                });
                
                updateTriggerText(type);

                if (type === 'site' || type === 'division') {
                    if (type === 'division') updateShiftOptions();
                    updateGroupOptions();
                } else if (type === 'group') {
                    updateModelOptions();
                }

                runWithLoading(() => {
                    applyFilters();
                }, '필터 조건 적용 중...');
            });

            updateTriggerText(type);
        }

        function updateTriggerText(type) {
            const trigger = document.getElementById(`${type}-trigger`);
            if (!trigger) return;

            const allItems = type === 'site' ? activeFilters.sites : (type === 'group' ? activeFilters.groups : (type === 'division' ? activeFilters.divisions : (type === 'shift' ? activeFilters.shifts : (type === 'model' ? activeFilters.models : activeFilters.months))));
            const selectedItems = type === 'site' ? activeFilters.selectedSites : (type === 'group' ? activeFilters.selectedGroups : (type === 'division' ? activeFilters.selectedDivisions : (type === 'shift' ? activeFilters.selectedShifts : (type === 'model' ? activeFilters.selectedModels : activeFilters.selectedMonths))));

            if (selectedItems.length === 0) {
                trigger.textContent = '선택 없음';
                trigger.style.color = 'var(--text-secondary)';
            } else if (allItems.length > 0 && selectedItems.length === allItems.length) {
                trigger.textContent = '전체보기';
                trigger.style.color = 'var(--text-primary)';
            } else {
                if (selectedItems.length <= 2) {
                    trigger.textContent = selectedItems.join(', ');
                } else {
                    trigger.textContent = `${selectedItems[0]} 외 ${selectedItems.length - 1}개`;
                }
                trigger.style.color = 'var(--text-primary)';
            }
        }

        function toggleDropdown(type) {
            const options = document.getElementById(`${type}-options`);
            if (!options) return;
            
            const isActive = options.classList.contains('active');
            
            document.querySelectorAll('.multiselect-options').forEach(el => {
                el.classList.remove('active');
            });
            
            if (!isActive) {
                options.classList.add('active');
            }
        }

        document.addEventListener('click', (e) => {
            if (!e.target.closest('.multiselect-container')) {
                document.querySelectorAll('.multiselect-options').forEach(el => {
                    el.classList.remove('active');
                });
            }
        });

        let searchDebounceTimer = null;
        // 검색창에서 Enter: 바로 검색을 적용하고 첫 번째 결과의 상세 팝업을 엶 (여러 건이면 건수 안내)
        searchModel.addEventListener('keydown', (e) => {
            if (e.key !== 'Enter' || e.isComposing) return;
            e.preventDefault();
            clearTimeout(searchDebounceTimer);
            applyFilters();
            hideQueryLoading();
            if (!searchModel.value.trim()) return;
            if (!filteredData || filteredData.length === 0) {
                showToast('🔍 검색 결과가 없습니다.');
                return;
            }
            selectMainRow(filteredData[0]);
            showItemDetail(filteredData[0]);
            if (filteredData.length > 1) showToast(`🔍 ${filteredData.length}건 중 첫 번째를 열었습니다. 다른 호기는 표에서 선택 후 Enter 또는 더블클릭`);
        });
        searchModel.addEventListener('input', () => {
            showQueryLoading('검색 조건 반영 중...');
            clearTimeout(searchDebounceTimer);
            searchDebounceTimer = setTimeout(() => {
                runWithLoading(() => {
                    applyFilters();
                }, '데이터 검색 및 조회 중...');
            }, 180);
        });

        checkUnmapped.addEventListener('change', () => {
            runWithLoading(() => {
                applyFilters();
            }, '미매칭 데이터 필터링 중...');
        });

        function switchTab(tabId) {
            if (tabId === 'pivot') tabId = 'summary';
            currentTab = tabId;
            tabMain.classList.toggle('active', tabId === 'main');
            if (tabSummary) tabSummary.classList.toggle('active', tabId === 'summary');
            const tabComp = document.getElementById('tab-component');
            if (tabComp) tabComp.classList.toggle('active', tabId === 'component');
            
            if (tabId === 'summary') {
                populateCompareSelects();
            }
            
            // Save active tab in localStorage
            localStorage.setItem('mps_active_tab', tabId);
            
            // 탭 변경 시 마스터 에디터 닫기
            const overlay = document.getElementById('master-editor-overlay');
            if (overlay) overlay.style.display = 'none';
            document.body.style.overflow = 'auto';

            let tabName = '생산계획';
            if (tabId === 'summary') tabName = '요약 대시보드';
            else if (tabId === 'component') tabName = '가공품 소요 현황';

            runWithLoading(() => {
                if (!activeFilters.sites || activeFilters.sites.length === 0) {
                    populateFilters();
                }
                applyFilters();
            }, `${tabName} 데이터 조회 중...`);
        }

        tabMain.addEventListener('click', () => switchTab('main'));
        if (tabSummary) tabSummary.addEventListener('click', () => switchTab('summary'));
        const tabComp = document.getElementById('tab-component');
        if (tabComp) tabComp.addEventListener('click', () => switchTab('component'));

        document.getElementById('tab-master').onclick = function(e) {
            e.preventDefault();
            toggleMasterEditor();
        };




        function toggleMasterEditor() {
            try {
                const overlay = document.getElementById('master-editor-overlay');
                if (!overlay) return;
                
                const isVisible = overlay.style.display === 'flex';
                
                if (isVisible) {
                    overlay.style.display = 'none';
                    document.body.style.overflow = 'auto';
                } else {
                    overlay.style.display = 'flex';
                    document.body.style.overflow = 'hidden';
                    loadSiteMaster();
                }
            } catch (err) {
                console.error('Failed to toggle master editor:', err);
                alert('사이트 마스터를 열 수 없습니다: ' + err.message);
            }
        }

        const koNumericCollator = new Intl.Collator('ko', { numeric: true });

        function applyFilters() {
            const searchVal = searchModel.value.toLowerCase().trim();
            const unmappedOnly = checkUnmapped.checked;

            // Set 변환으로 다중 필터 O(1) 해시 조회 적용
            const groupSet = new Set(activeFilters.selectedGroups);
            const monthSet = new Set(activeFilters.selectedMonths);
            const divisionSet = new Set(activeFilters.selectedDivisions);
            const shiftSet = new Set(activeFilters.selectedShifts);
            const modelSet = new Set(activeFilters.selectedModels);

            const isAllGroupsSelected = activeFilters.selectedGroups.length === activeFilters.groups.length;
            const isAllMonthsSelected = activeFilters.selectedMonths.length === activeFilters.months.length;
            const isAllShiftsSelected = activeFilters.selectedShifts.length === activeFilters.shifts.length;
            const isAllModelsSelected = activeFilters.selectedModels.length === activeFilters.models.length;
            const hasAnyComponent = (sapData['component_1842'] && sapData['component_1842'].length > 0) || (sapData['component_1840'] && sapData['component_1840'].length > 0);

            // 전체 데이터 (매칭 + 미매칭) 통합
            const combinedData = [...rawData, ...unusedData];

            filteredData = combinedData.filter(row => {
                // '미매칭만 보기' 체크 시 필터링
                if (unmappedOnly && !row.isUnmapped) return false;

                if (!isSiteMatch(row['Site'], activeFilters.selectedSites, activeFilters.sites)) return false;

                const rowGroup = row['Group'] || '';
                if (!(groupSet.has(rowGroup) || (!rowGroup && isAllGroupsSelected))) return false;

                const rowMonth = row['Month'] || '';
                if (!(monthSet.has(rowMonth) || (!rowMonth && isAllMonthsSelected))) return false;

                const division = getDivision(row['Group']);
                if (!divisionSet.has(division)) return false;
                
                const isNamsan = isNamsanSite(row['Site'], row.LineName);
                if (isNamsan && !isAllShiftsSelected) {
                    const shift = getShift(row);
                    if (!shiftSet.has(shift)) return false;
                }

                const rowModel = row['Model'] || row['UnmappedModel'] || '';
                if (!(modelSet.has(rowModel) || (!rowModel && isAllModelsSelected))) return false;

                if (!searchVal) return true;

                // 검색 대상 컬럼 통합 (캐싱된 소문자 필드 우선 사용)
                if (row._modelLower === undefined) row._modelLower = rowModel.toLowerCase();
                if (row._productLower === undefined) row._productLower = (row['Product'] || row['ProductName'] || '').toLowerCase();
                if (row._codeLower === undefined) row._codeLower = (row['Code'] || row['ModelCode'] || '').toLowerCase();

                if (row._modelLower.includes(searchVal) || row._productLower.includes(searchVal) || row._codeLower.includes(searchVal)) {
                    return true;
                }
                // S/O 시리얼 · Sales Doc(S/O) · 생산오더 번호 (SAP 결합 후 값이 생기므로 캐시하지 않음)
                if (`${row.Serial || ''} ${row.SalesDoc || ''} ${row.OrderNum || ''}`.toLowerCase().includes(searchVal)) {
                    return true;
                }

                if (hasAnyComponent && !row.isUnmapped) {
                    let blob = '';
                    if (row.Serial && row.Serial !== '-') blob = compSearchBlobBySerial[row.Serial] || '';
                    if (!blob && row.SalesDoc && row.SalesDoc !== '-') blob = compSearchBlobBySalesDoc[row.SalesDoc] || '';
                    if (blob && blob.includes(searchVal)) return true;
                }

                return false;
            });

            // 정렬 적용
            if (currentSortKey && currentSortDirection) {
                filteredData.sort((a, b) => {
                    let valA = getCellValue(a, currentSortKey);
                    let valB = getCellValue(b, currentSortKey);
                    
                    if (currentSortKey === 'Qty') {
                        const numA = parseInt(valA) || 0;
                        const numB = parseInt(valB) || 0;
                        return currentSortDirection === 'asc' ? numA - numB : numB - numA;
                    }
                    
                    if (currentSortKey === 'Month') {
                        const numA = parseInt(valA.replace(/[^0-9]/g, '')) || 0;
                        const numB = parseInt(valB.replace(/[^0-9]/g, '')) || 0;
                        return currentSortDirection === 'asc' ? numA - numB : numB - numA;
                    }
                    
                    return currentSortDirection === 'asc' 
                        ? koNumericCollator.compare(valA, valB) 
                        : koNumericCollator.compare(valB, valA);
                });
            }

            const totalQtySum = filteredData.reduce((acc, row) => acc + (parseInt(row.Qty) || 0), 0);
            totalRowsSpan.textContent = totalQtySum.toLocaleString();

            const sapCount = filteredData.filter(r => r.Serial || r.SalesDoc || (r.Product && r.Product.includes('결합'))).length;
            const sapEl = document.getElementById('sap-rows');
            if (sapEl) sapEl.textContent = sapCount.toLocaleString();

            const exportSection = document.getElementById('export-section');
            if (exportSection) {
                exportSection.style.display = filteredData.length > 0 ? 'flex' : 'none';
            }
            const copySalesDocBtn = document.getElementById('copy-salesdoc-btn');
            if (copySalesDocBtn) {
                copySalesDocBtn.style.display = sapCount > 0 ? 'flex' : 'none';
            }

            if (currentTab === 'pivot') {
                const tableContainer = document.getElementById('table-container');
                const summaryContainer = document.getElementById('summary-container');
                const dualContainer = document.getElementById('dual-container');
                const pivotContainer = document.getElementById('pivot-container');
                const componentContainer = document.getElementById('component-container');
                
                tableContainer.style.display = 'none';
                summaryContainer.style.display = 'none';
                dualContainer.style.display = 'none';
                if (componentContainer) componentContainer.style.display = 'none';
                if (pivotContainer) pivotContainer.style.display = 'flex';
                updatePivot();
            } else if (currentTab === 'summary') {
                const pivotContainer = document.getElementById('pivot-container');
                if (pivotContainer) pivotContainer.style.display = 'none';
                const componentContainer = document.getElementById('component-container');
                if (componentContainer) componentContainer.style.display = 'none';
                if (window.compareMode) {
                    applyComparisonFilters();
                } else {
                    renderSummaryTable();
                }
            } else if (currentTab === 'component') {
                const pivotContainer = document.getElementById('pivot-container');
                if (pivotContainer) pivotContainer.style.display = 'none';
                const tableContainer = document.getElementById('table-container');
                if (tableContainer) tableContainer.style.display = 'none';
                const summaryContainer = document.getElementById('summary-container');
                if (summaryContainer) summaryContainer.style.display = 'none';
                const componentContainer = document.getElementById('component-container');
                if (componentContainer) componentContainer.style.display = 'flex';
                rebuildComponentMaterialDropdown();
                renderComponentTable();
            } else {
                const pivotContainer = document.getElementById('pivot-container');
                if (pivotContainer) pivotContainer.style.display = 'none';
                const componentContainer = document.getElementById('component-container');
                if (componentContainer) componentContainer.style.display = 'none';
                renderTable();
            }
        }

        function moveRow(index, direction, type) {
            if (type === 'summary') {
                const rows = window.currentSummaryRows;
                if (!rows) return;
                const newIndex = index + direction;
                if (newIndex < 0 || newIndex >= rows.length) return;
                
                const temp = rows[index];
                rows[index] = rows[newIndex];
                rows[newIndex] = temp;
                
                renderSummaryTable();
            } else if (type === 'comparison') {
                const rows = window.currentComparisonRows;
                if (!rows) return;
                const newIndex = index + direction;
                if (newIndex < 0 || newIndex >= rows.length) return;
                
                const temp = rows[index];
                rows[index] = rows[newIndex];
                rows[newIndex] = temp;
                
                applyComparisonFilters();
            } else if (type === 'pivot') {
                const rows = window.currentPivotRows;
                if (!rows) return;
                const newIndex = index + direction;
                if (newIndex < 0 || newIndex >= rows.length) return;
                
                const temp = rows[index];
                rows[index] = rows[newIndex];
                rows[newIndex] = temp;
                
                updatePivot();
            }
            if (typeof clearCellSelection === 'function') {
                clearCellSelection();
            }
        }

        function getSummaryViewOptions() {
            const showDivEl = document.getElementById('summary-show-div');
            const showGroupEl = document.getElementById('summary-show-group');
            const showModelEl = document.getElementById('summary-show-model');
            const showSiteEl = document.getElementById('summary-show-site');
            const showMonthEl = document.getElementById('summary-show-month');
            const showDiv = showDivEl ? showDivEl.checked : true;
            const showGroup = showGroupEl ? showGroupEl.checked : true;
            const showModel = showModelEl ? showModelEl.checked : true;
            const showSite = showSiteEl ? showSiteEl.checked : true;
            const showMonth = showMonthEl ? showMonthEl.checked : true;
            const useCustomGroups = true;
            return { showDiv, showGroup, showModel, showSite, showMonth, useCustomGroups };
        }

        function updateSummaryMergeButtonUI() {
            const btn = document.getElementById('btn-summary-group-total');
            const showModelEl = document.getElementById('summary-show-model');
            if (!btn || !showModelEl) return;
            const isMerged = !showModelEl.checked;
            if (isMerged) {
                btn.style.background = 'rgba(16, 185, 129, 0.18)';
                btn.style.color = '#10b981';
                btn.style.borderColor = '#10b981';
                btn.innerHTML = '✅ 기종 통합 적용 중 (기종분류 전체 보기)';
            } else {
                btn.style.background = 'var(--surface-hover)';
                btn.style.color = 'var(--text-primary)';
                btn.style.borderColor = 'var(--border-color)';
                btn.innerHTML = '📊 기종 통합 (기종분류 전체 소요량)';
            }
        }

        function toggleSummaryModelMerge() {
            const showModelEl = document.getElementById('summary-show-model');
            if (!showModelEl) return;
            showModelEl.checked = !showModelEl.checked;
            onSummaryViewOptionChange();
        }

        function onSummaryViewOptionChange() {
            updateSummaryMergeButtonUI();
            const opts = getSummaryViewOptions();
            localStorage.setItem('mps_summary_view_opts', JSON.stringify(opts));
            window.lastSummaryKeys = null;
            window.currentSummaryRows = null;
            window.lastComparisonKeys = null;
            window.currentComparisonRows = null;
            if (window.compareMode) {
                applyComparisonFilters();
            } else {
                renderSummaryTable();
            }
        }

        function resolveSummaryModelName(rawModel, useCustomGroups) {
            if (!useCustomGroups || !window.pivotCustomGroups || window.pivotCustomGroups.length === 0) {
                return rawModel;
            }
            for (const g of window.pivotCustomGroups) {
                if (g.models && g.models.includes(rawModel)) {
                    return g.name;
                }
            }
            return rawModel;
        }

        function renderSummaryTable() {
            const tableContainer = document.getElementById('table-container');
            const summaryContainer = document.getElementById('summary-container');
            const dualContainer = document.getElementById('dual-container');
            
            tableContainer.style.display = 'none';
            summaryContainer.style.display = 'block';
            dualContainer.style.display = 'none';
            
            updateSummaryMergeButtonUI();
            const { showDiv, showGroup, showModel, showSite, showMonth, useCustomGroups } = getSummaryViewOptions();
            const activeDimCount = (showDiv ? 1 : 0) + (showGroup ? 1 : 0) + (showModel ? 1 : 0) + (showSite ? 1 : 0);

            const summaryHead = document.getElementById('summary-head');
            const summaryBody = document.getElementById('summary-body');
            
            summaryHead.innerHTML = '';
            summaryBody.innerHTML = '';
            
            // 1. Get sorted unique months from filteredData
            const monthsSet = new Set();
            filteredData.forEach(row => {
                if (row.Month) {
                    monthsSet.add(row.Month);
                }
            });
            const sortedMonths = sortMonthsChronologically(Array.from(monthsSet));
            const monthCount = sortedMonths.length;
            
            // 2. Build header row
            const trHead = document.createElement('tr');

            // Move column header
            const thMove = document.createElement('th');
            thMove.textContent = '순서';
            thMove.style.textAlign = 'center';
            thMove.style.width = '60px';
            trHead.appendChild(thMove);
            
            if (activeDimCount === 0) {
                const thAll = document.createElement('th');
                thAll.textContent = '구분';
                thAll.style.textAlign = 'center';
                thAll.style.width = '20%';
                trHead.appendChild(thAll);
            } else {
                if (showDiv) {
                    const thDiv = document.createElement('th');
                    thDiv.textContent = '구분';
                    thDiv.style.textAlign = 'center';
                    thDiv.style.width = '8%';
                    trHead.appendChild(thDiv);
                }
                
                if (showGroup) {
                    const thGroup = document.createElement('th');
                    thGroup.textContent = '기종분류';
                    thGroup.style.textAlign = 'center';
                    thGroup.style.width = showModel ? '16%' : '24%';
                    trHead.appendChild(thGroup);
                }
                
                if (showModel) {
                    const thModel = document.createElement('th');
                    thModel.textContent = useCustomGroups && window.pivotCustomGroups && window.pivotCustomGroups.length > 0 ? '기종/그룹' : '기종';
                    thModel.style.textAlign = 'center';
                    thModel.style.width = '16%';
                    trHead.appendChild(thModel);
                }
                
                if (showSite) {
                    const thSite = document.createElement('th');
                    thSite.textContent = '생산처';
                    thSite.style.textAlign = 'center';
                    thSite.style.width = '11%';
                    trHead.appendChild(thSite);
                }
            }
            
            // Dynamic month headers
            if (showMonth) {
                sortedMonths.forEach(month => {
                    const thMonth = document.createElement('th');
                    thMonth.textContent = month;
                    thMonth.style.textAlign = 'right';
                    thMonth.classList.add('month-cell');
                    trHead.appendChild(thMonth);
                });
            }
            
            const thTotal = document.createElement('th');
            thTotal.textContent = '합계';
            thTotal.style.textAlign = 'right';
            thTotal.style.width = '7%';
            thTotal.classList.add('total-cell');
            trHead.appendChild(thTotal);

            const thAvg = document.createElement('th');
            thAvg.textContent = '월평균';
            thAvg.style.textAlign = 'right';
            thAvg.style.width = '7%';
            thAvg.classList.add('total-cell');
            trHead.appendChild(thAvg);
            
            summaryHead.appendChild(trHead);
            
            // 3. Group data by (division, group, model, site) and month
            const pivotData = {};
            filteredData.forEach(row => {
                const division = showDiv ? (getDivision(row.Group) || '기타') : '전체';
                const group = showGroup ? (row.Group || '-') : '전체';
                const rawModel = row.isUnmapped ? (row['UnmappedModel'] || row['Model'] || '-') : (row.Model || '-');
                const model = showModel ? resolveSummaryModelName(rawModel, useCustomGroups) : '전체';
                const site = showSite ? (row.Site || '-') : '전체';
                const month = row.Month || '-';
                const qty = parseInt(row.Qty) || 0;
                
                const rowKey = `${division}||${group}||${model}||${site}`;
                if (!pivotData[rowKey]) {
                    pivotData[rowKey] = {
                        division,
                        group,
                        model,
                        site,
                        monthlyQty: {}
                    };
                }
                
                if (!pivotData[rowKey].monthlyQty[month]) {
                    pivotData[rowKey].monthlyQty[month] = 0;
                }
                pivotData[rowKey].monthlyQty[month] += qty;
            });
            
            let rowList = Object.values(pivotData);
            
            // 4. Sort rowList by division -> group -> model -> site
            rowList.sort((a, b) => {
                const divComp = a.division.localeCompare(b.division, 'ko');
                if (divComp !== 0) return divComp;
                
                const grpComp = a.group.localeCompare(b.group, 'ko');
                if (grpComp !== 0) return grpComp;
                
                const modelComp = a.model.localeCompare(b.model, 'ko');
                if (modelComp !== 0) return modelComp;
                
                return a.site.localeCompare(b.site, 'ko');
            });

            // Keep custom sorting if row keys are the same, while always applying fresh monthlyQty
            const currentKeys = rowList.map(item => `${item.division}||${item.group}||${item.model}||${item.site}`).join('##');
            if (window.lastSummaryKeys === currentKeys && window.currentSummaryRows) {
                rowList = window.currentSummaryRows.map(oldRow => {
                    const k = `${oldRow.division}||${oldRow.group}||${oldRow.model}||${oldRow.site}`;
                    return pivotData[k] || oldRow;
                });
                window.currentSummaryRows = rowList;
            } else {
                window.currentSummaryRows = rowList;
                window.lastSummaryKeys = currentKeys;
            }
            
            // 5. Calculate rowspans for cell merging
            let i = 0;
            while (i < rowList.length) {
                let j = i;
                while (j < rowList.length && rowList[j].division === rowList[i].division) {
                    j++;
                }
                const divCount = j - i;
                
                let k = i;
                while (k < j) {
                    let l = k;
                    while (l < j && rowList[l].group === rowList[k].group) {
                        l++;
                    }
                    const grpCount = l - k;
                    
                    rowList[k].grpSpan = grpCount;
                    for (let m = k + 1; m < l; m++) {
                        rowList[m].grpSpan = 0;
                    }
                    
                    // Inside group k to l, calculate model rowspan
                    let n = k;
                    while (n < l) {
                        let p = n;
                        while (p < l && rowList[p].model === rowList[n].model) {
                            p++;
                        }
                        const modelCount = p - n;
                        
                        rowList[n].modelSpan = modelCount;
                        for (let m = n + 1; m < p; m++) {
                            rowList[m].modelSpan = 0;
                        }
                        n = p;
                    }
                    
                    k = l;
                }
                
                rowList[i].divSpan = divCount;
                for (let m = i + 1; m < j; m++) {
                    rowList[m].divSpan = 0;
                }
                
                i = j;
            }
            
            // 6. Render rows
            const monthTotals = {};
            sortedMonths.forEach(m => { monthTotals[m] = 0; });
            let grandTotal = 0;

            const summaryFrag = document.createDocumentFragment();
            rowList.forEach((item, idx) => {
                const tr = document.createElement('tr');
                
                const isLastRow = (idx === rowList.length - 1);
                const nextItem = isLastRow ? null : rowList[idx + 1];
                const isGroupLast = isLastRow || (nextItem && nextItem.grpSpan > 0);
                const isModelLast = isLastRow || (nextItem && nextItem.modelSpan > 0);

                // Move buttons cell (Sort column)
                const tdSort = document.createElement('td');
                tdSort.style.textAlign = 'center';
                tdSort.style.verticalAlign = 'middle';
                
                const btnContainer = document.createElement('div');
                btnContainer.style.display = 'flex';
                btnContainer.style.gap = '4px';
                btnContainer.style.justifyContent = 'center';
                
                const btnUp = document.createElement('button');
                btnUp.className = 'row-move-btn';
                btnUp.textContent = '▲';
                btnUp.title = '위로 이동';
                btnUp.onclick = (e) => {
                    e.stopPropagation();
                    moveRow(idx, -1, 'summary');
                };
                
                const btnDown = document.createElement('button');
                btnDown.className = 'row-move-btn';
                btnDown.textContent = '▼';
                btnDown.title = '아래로 이동';
                btnDown.onclick = (e) => {
                    e.stopPropagation();
                    moveRow(idx, 1, 'summary');
                };
                
                btnContainer.appendChild(btnUp);
                btnContainer.appendChild(btnDown);
                tdSort.appendChild(btnContainer);
                
                if (isGroupLast) {
                    tdSort.classList.add('border-bottom-thick');
                } else if (isModelLast) {
                    tdSort.classList.add('border-bottom-medium');
                }
                tr.appendChild(tdSort);
                
                if (activeDimCount === 0) {
                    const tdAll = document.createElement('td');
                    tdAll.textContent = '전체 합계';
                    tdAll.style.textAlign = 'center';
                    tdAll.style.fontWeight = 'bold';
                    tdAll.classList.add('border-bottom-thick');
                    tr.appendChild(tdAll);
                } else {
                    // Division Cell (with rowspan if applicable)
                    if (showDiv && item.divSpan > 0) {
                        const tdDiv = document.createElement('td');
                        tdDiv.textContent = item.division;
                        tdDiv.rowSpan = item.divSpan;
                        tdDiv.style.textAlign = 'center';
                        tdDiv.style.fontWeight = 'bold';
                        tdDiv.style.background = 'var(--surface-hover)';
                        tdDiv.style.borderRight = '1px solid var(--border-color)';
                        tdDiv.classList.add('border-bottom-thick');
                        tr.appendChild(tdDiv);
                    }
                    
                    // Group Cell (with rowspan if applicable)
                    if (showGroup && item.grpSpan > 0) {
                        const tdGroup = document.createElement('td');
                        tdGroup.textContent = item.group;
                        tdGroup.rowSpan = item.grpSpan;
                        tdGroup.style.fontWeight = showModel ? '500' : '600';
                        tdGroup.style.background = 'rgba(255, 255, 255, 0.02)';
                        tdGroup.style.borderRight = '1px solid var(--border-color)';
                        tdGroup.classList.add('border-bottom-thick');
                        tr.appendChild(tdGroup);
                    }
                    
                    // Model Cell (with rowspan if applicable)
                    if (showModel && item.modelSpan > 0) {
                        const tdModel = document.createElement('td');
                        tdModel.textContent = item.model;
                        tdModel.rowSpan = item.modelSpan;
                        tdModel.style.fontWeight = '500';
                        tdModel.style.background = 'rgba(255, 255, 255, 0.01)';
                        tdModel.style.borderRight = '1px solid var(--border-color)';
                        
                        const endIdx = idx + item.modelSpan - 1;
                        const endItemNext = (endIdx === rowList.length - 1) ? null : rowList[endIdx + 1];
                        const isModelEndGroupLast = (endIdx === rowList.length - 1) || (endItemNext && endItemNext.grpSpan > 0);
                        
                        if (isModelEndGroupLast) {
                            tdModel.classList.add('border-bottom-thick');
                        } else {
                            tdModel.classList.add('border-bottom-medium');
                        }
                        tr.appendChild(tdModel);
                    }
                    
                    // Site Cell
                    if (showSite) {
                        const tdSite = document.createElement('td');
                        tdSite.textContent = item.site;
                        tdSite.style.textAlign = 'center';
                        if (isGroupLast) {
                            tdSite.classList.add('border-bottom-thick');
                        } else if (isModelLast) {
                            tdSite.classList.add('border-bottom-medium');
                        }
                        tr.appendChild(tdSite);
                    }
                }
                
                // Monthly Qty Cells
                let rowSum = 0;
                sortedMonths.forEach(month => {
                    const qty = item.monthlyQty[month] || 0;
                    rowSum += qty;
                    monthTotals[month] += qty;
                    if (showMonth) {
                        const tdMonthVal = document.createElement('td');
                        tdMonthVal.textContent = qty > 0 ? qty.toLocaleString() : '-';
                        tdMonthVal.style.textAlign = 'right';
                        tdMonthVal.classList.add('month-cell');
                        if (isGroupLast) {
                            tdMonthVal.classList.add('border-bottom-thick');
                        } else if (isModelLast) {
                            tdMonthVal.classList.add('border-bottom-medium');
                        }
                        if (qty > 0) {
                            tdMonthVal.style.fontWeight = '500';
                        } else {
                            tdMonthVal.style.color = 'var(--text-secondary)';
                            tdMonthVal.style.opacity = '0.5';
                        }
                        tr.appendChild(tdMonthVal);
                    }
                });
                grandTotal += rowSum;
                
                // Row Total Cell
                const tdTotalVal = document.createElement('td');
                tdTotalVal.textContent = rowSum.toLocaleString();
                tdTotalVal.style.textAlign = 'right';
                tdTotalVal.style.fontWeight = 'bold';
                tdTotalVal.style.color = 'var(--success)';
                tdTotalVal.style.background = 'rgba(16, 185, 129, 0.05)';
                tdTotalVal.classList.add('total-cell');
                if (isGroupLast) {
                    tdTotalVal.classList.add('border-bottom-thick');
                } else if (isModelLast) {
                    tdTotalVal.classList.add('border-bottom-medium');
                }
                tr.appendChild(tdTotalVal);

                // Row Monthly Average Cell (소수점 첫째자리)
                const tdAvgVal = document.createElement('td');
                const rowAvg = monthCount > 0 ? (rowSum / monthCount) : 0;
                tdAvgVal.textContent = (rowSum > 0 && monthCount > 0) ? rowAvg.toFixed(1) : '-';
                tdAvgVal.style.textAlign = 'right';
                tdAvgVal.style.fontWeight = 'bold';
                tdAvgVal.style.color = 'var(--accent-color)';
                tdAvgVal.style.background = 'rgba(59, 130, 246, 0.05)';
                tdAvgVal.classList.add('total-cell');
                if (isGroupLast) {
                    tdAvgVal.classList.add('border-bottom-thick');
                } else if (isModelLast) {
                    tdAvgVal.classList.add('border-bottom-medium');
                }
                tr.appendChild(tdAvgVal);
                
                summaryFrag.appendChild(tr);
            });

            // 7. Bottom Grand Total Row
            if (rowList.length > 0) {
                const trTotal = document.createElement('tr');
                trTotal.style.fontWeight = 'bold';
                trTotal.style.background = 'rgba(59, 130, 246, 0.08)';
                trTotal.style.borderTop = '2px double var(--border-color)';
                trTotal.style.borderBottom = '2px double var(--border-color)';

                const tdLabel = document.createElement('td');
                tdLabel.textContent = '합계';
                tdLabel.colSpan = 1 + (activeDimCount || 1);
                tdLabel.style.textAlign = 'center';
                tdLabel.style.background = 'var(--surface-hover)';
                trTotal.appendChild(tdLabel);

                if (showMonth) {
                    sortedMonths.forEach(month => {
                        const tdM = document.createElement('td');
                        const mVal = monthTotals[month] || 0;
                        tdM.textContent = mVal > 0 ? mVal.toLocaleString() : '-';
                        tdM.style.textAlign = 'right';
                        tdM.classList.add('month-cell');
                        trTotal.appendChild(tdM);
                    });
                }

                const tdGrandTotal = document.createElement('td');
                tdGrandTotal.textContent = grandTotal > 0 ? grandTotal.toLocaleString() : '-';
                tdGrandTotal.style.textAlign = 'right';
                tdGrandTotal.style.color = 'var(--success)';
                tdGrandTotal.classList.add('total-cell');
                trTotal.appendChild(tdGrandTotal);

                const tdGrandAvg = document.createElement('td');
                const grandAvg = monthCount > 0 ? (grandTotal / monthCount) : 0;
                tdGrandAvg.textContent = (grandTotal > 0 && monthCount > 0) ? grandAvg.toFixed(1) : '-';
                tdGrandAvg.style.textAlign = 'right';
                tdGrandAvg.style.color = 'var(--accent-color)';
                tdGrandAvg.classList.add('total-cell');
                trTotal.appendChild(tdGrandAvg);

                summaryFrag.appendChild(trTotal);
            }

            summaryBody.appendChild(summaryFrag);
        }

        window.compareMode = false;
        window.compareRawA = [];
        window.compareRawB = [];

        function filterDataset(dataset) {
            const searchVal = searchModel.value.toLowerCase();
            const unmappedOnly = checkUnmapped.checked;
            
            return dataset.filter(row => {
                if (unmappedOnly && !row.isUnmapped) return false;

                const matchSite = isSiteMatch(row['Site'], activeFilters.selectedSites, activeFilters.sites);
                const matchGroup = activeFilters.selectedGroups.includes(row['Group'] || '') || (!row['Group'] && activeFilters.selectedGroups.length === activeFilters.groups.length);
                const matchMonth = activeFilters.selectedMonths.includes(row['Month'] || '') || (!row['Month'] && activeFilters.selectedMonths.length === activeFilters.months.length);
                const division = getDivision(row['Group']);
                const matchDivision = activeFilters.selectedDivisions.includes(division);
                
                const shift = getShift(row);
                const isNamsan = isNamsanSite(row['Site'], row.LineName);
                const isAllShiftsSelected = activeFilters.selectedShifts.length === activeFilters.shifts.length;
                const matchShift = !isNamsan || isAllShiftsSelected || activeFilters.selectedShifts.includes(shift);

                const rowModel = row['Model'] || row['UnmappedModel'] || '';
                const matchModel = activeFilters.selectedModels.includes(rowModel) || (!rowModel && activeFilters.selectedModels.length === activeFilters.models.length);

                const model = (row['Model'] || row['UnmappedModel'] || '').toLowerCase();
                const product = (row['Product'] || row['ProductName'] || '').toLowerCase();
                const code = (row['Code'] || row['ModelCode'] || '').toLowerCase();

                const matchSearch = !searchVal || 
                                   model.includes(searchVal) ||
                                   product.includes(searchVal) ||
                                   code.includes(searchVal);
                
                return matchSite && matchGroup && matchMonth && matchDivision && matchShift && matchModel && matchSearch;
            });
        }

        function populateCompareSelects() {
            const selectA = document.getElementById('compare-file-a');
            const selectB = document.getElementById('compare-file-b');
            if (!selectA || !selectB) return;

            const currentValA = selectA.value;
            const currentValB = selectB.value;

            selectA.innerHTML = '<option value="">-- 파일 선택 --</option>';
            selectB.innerHTML = '<option value="">-- 파일 선택 --</option>';

            savedMpsFiles.forEach(file => {
                const optA = document.createElement('option');
                optA.value = file.filename;
                optA.textContent = file.filename;
                selectA.appendChild(optA);

                const optB = document.createElement('option');
                optB.value = file.filename;
                optB.textContent = file.filename;
                selectB.appendChild(optB);
            });

            if (currentValA && savedMpsFiles.some(f => f.filename === currentValA)) selectA.value = currentValA;
            if (currentValB && savedMpsFiles.some(f => f.filename === currentValB)) selectB.value = currentValB;
        }

        async function runComparison() {
            const fileA = document.getElementById('compare-file-a').value;
            const fileB = document.getElementById('compare-file-b').value;
            const intersectionOnly = document.getElementById('compare-intersection-only').checked;

            if (!fileA || !fileB) {
                alert('비교할 두 파일을 모두 선택해 주세요.');
                return;
            }
            if (fileA === fileB) {
                alert('서로 다른 두 파일을 선택해 주세요.');
                return;
            }

            const compareBtn = document.getElementById('compare-btn');
            compareBtn.disabled = true;
            compareBtn.textContent = '⌛ 비교 분석 중...';

            try {
                const rules = {
                    siteMaster: manualSiteMap,
                    realSiteLookup: realSiteLookup
                };

                const resA = await fetch('/api/extract-saved', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ filename: fileA, rules })
                });
                if (!resA.ok) throw new Error(`${fileA} 분석 실패`);
                const dataA = await resA.json();

                const resB = await fetch('/api/extract-saved', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ filename: fileB, rules })
                });
                if (!resB.ok) throw new Error(`${fileB} 분석 실패`);
                const dataB = await resB.json();

                const rawA = [...(dataA.finalResults || []), ...(dataA.unusedData || []).map(r => ({ ...r, isUnmapped: true }))];
                const rawB = [...(dataB.finalResults || []), ...(dataB.unusedData || []).map(r => ({ ...r, isUnmapped: true }))];

                // 만약 서버에 저장되어 있거나 사용자가 등록한 SAP 데이터가 있으면 비교 데이터에도 자동 결합 수행
                const hasSapCompare = (sapData['1842'] && sapData['1842'].length > 0) || (sapData['1840'] && sapData['1840'].length > 0);
                if (hasSapCompare) {
                    console.log('[Auto-Join Comparison] Automatically joining SAP details for comparison...');
                    
                    const rawListA = rawA.filter(r => !r.isUnmapped);
                    const unusedListA = rawA.filter(r => r.isUnmapped);
                    const joinedA = performSapJoin(rawListA, unusedListA, sapData);
                    window.compareRawA = [...joinedA.rawData, ...joinedA.unusedData];

                    const rawListB = rawB.filter(r => !r.isUnmapped);
                    const unusedListB = rawB.filter(r => r.isUnmapped);
                    const joinedB = performSapJoin(rawListB, unusedListB, sapData);
                    window.compareRawB = [...joinedB.rawData, ...joinedB.unusedData];
                } else {
                    window.compareRawA = rawA;
                    window.compareRawB = rawB;
                }
                window.compareMode = true;
                window.lastComparisonKeys = null;
                window.currentComparisonRows = null;

                populateFilters();
                document.getElementById('compare-exit-btn').style.display = 'inline-block';
                applyComparisonFilters();
            } catch (err) {
                alert('비교 중 오류가 발생했습니다: ' + err.message);
                console.error(err);
            } finally {
                compareBtn.disabled = false;
                compareBtn.textContent = '비교 실행';
            }
        }

        function exitComparison() {
            window.compareMode = false;
            window.lastComparisonKeys = null;
            window.currentComparisonRows = null;
            populateFilters();
            document.getElementById('compare-exit-btn').style.display = 'none';
            document.getElementById('compare-summary-cards').style.display = 'none';
            document.getElementById('compare-file-a').value = '';
            document.getElementById('compare-file-b').value = '';
            applyFilters();
        }

        function applyComparisonFilters() {
            const filteredA = filterDataset(window.compareRawA);
            const filteredB = filterDataset(window.compareRawB);
            const intersectionOnly = document.getElementById('compare-intersection-only').checked;
            renderComparisonTable(filteredA, filteredB, intersectionOnly);
        }

        function renderComparisonTable(filteredA, filteredB, intersectionOnly) {
            const tableContainer = document.getElementById('table-container');
            const summaryContainer = document.getElementById('summary-container');
            const dualContainer = document.getElementById('dual-container');
            
            tableContainer.style.display = 'none';
            summaryContainer.style.display = 'block';
            dualContainer.style.display = 'none';

            updateSummaryMergeButtonUI();
            const { showDiv, showGroup, showModel, showSite, showMonth, useCustomGroups } = getSummaryViewOptions();
            const activeDimCount = (showDiv ? 1 : 0) + (showGroup ? 1 : 0) + (showModel ? 1 : 0) + (showSite ? 1 : 0);
            
            const summaryHead = document.getElementById('summary-head');
            const summaryBody = document.getElementById('summary-body');
            
            summaryHead.innerHTML = '';
            summaryBody.innerHTML = '';

            const monthsA = new Set();
            filteredA.forEach(row => { if (row.Month) monthsA.add(row.Month); });
            const monthsB = new Set();
            filteredB.forEach(row => { if (row.Month) monthsB.add(row.Month); });

            const allMonths = new Set([...monthsA, ...monthsB]);
            const sorter = getChronologicalMonthSorter(Array.from(allMonths));

            const sortedMonthsA = sorter.sort(Array.from(monthsA));
            const sortedMonthsB = sorter.sort(Array.from(monthsB));
            const sortedAll = sorter.sort(Array.from(allMonths));

            let targetMonths = [];
            if (intersectionOnly) {
                targetMonths = sortedMonthsA.filter(m => monthsB.has(m));
            } else {
                if (sortedMonthsB.length > 0) {
                    const minBChrono = sorter.getChronoVal(sortedMonthsB[0]);
                    targetMonths = sortedAll.filter(m => {
                        // A에만 있고 B에는 없는 과거 월(삭제로 뜬 경우)은 분석에서 제외
                        if (monthsA.has(m) && !monthsB.has(m)) {
                            if (sorter.getChronoVal(m) < minBChrono) {
                                return false;
                            }
                        }
                        return true;
                    });
                } else {
                    targetMonths = sortedAll;
                }
            }

            const countMonthsA = targetMonths.filter(m => monthsA.has(m)).length || targetMonths.length;
            const countMonthsB = targetMonths.filter(m => monthsB.has(m)).length || targetMonths.length;

            const tr1 = document.createElement('tr');

            // Move header cell
            const thSort = document.createElement('th');
            thSort.textContent = '순서';
            thSort.rowSpan = 2;
            thSort.style.textAlign = 'center';
            thSort.style.width = '60px';
            tr1.appendChild(thSort);
            
            if (activeDimCount === 0) {
                const thAll = document.createElement('th');
                thAll.textContent = '구분';
                thAll.rowSpan = 2;
                thAll.style.textAlign = 'center';
                thAll.style.width = '18%';
                tr1.appendChild(thAll);
            } else {
                if (showDiv) {
                    const thDiv = document.createElement('th');
                    thDiv.textContent = '구분';
                    thDiv.rowSpan = 2;
                    thDiv.style.textAlign = 'center';
                    thDiv.style.width = '7%';
                    tr1.appendChild(thDiv);
                }

                if (showGroup) {
                    const thGroup = document.createElement('th');
                    thGroup.textContent = '기종분류';
                    thGroup.rowSpan = 2;
                    thGroup.style.textAlign = 'center';
                    thGroup.style.width = showModel ? '13%' : '20%';
                    tr1.appendChild(thGroup);
                }

                if (showModel) {
                    const thModel = document.createElement('th');
                    thModel.textContent = useCustomGroups && window.pivotCustomGroups && window.pivotCustomGroups.length > 0 ? '기종/그룹' : '기종';
                    thModel.rowSpan = 2;
                    thModel.style.textAlign = 'center';
                    thModel.style.width = '12%';
                    tr1.appendChild(thModel);
                }

                if (showSite) {
                    const thSite = document.createElement('th');
                    thSite.textContent = '생산처';
                    thSite.rowSpan = 2;
                    thSite.style.textAlign = 'center';
                    thSite.style.width = '9%';
                    tr1.appendChild(thSite);
                }
            }

            if (showMonth) {
                targetMonths.forEach(month => {
                    const thMonth = document.createElement('th');
                    thMonth.textContent = month;
                    thMonth.colSpan = 3;
                    thMonth.style.textAlign = 'center';
                    thMonth.classList.add('month-start-cell');
                    
                    const hasA = monthsA.has(month);
                    const hasB = monthsB.has(month);
                    if (!hasA || !hasB) {
                        thMonth.style.background = 'rgba(255, 255, 255, 0.03)';
                        thMonth.style.color = 'var(--text-secondary)';
                    }
                    tr1.appendChild(thMonth);
                });
            }

            const thTotal = document.createElement('th');
            thTotal.textContent = '합계';
            thTotal.colSpan = 3;
            thTotal.style.textAlign = 'center';
            thTotal.classList.add('month-start-cell');
            tr1.appendChild(thTotal);

            const thAvg = document.createElement('th');
            thAvg.textContent = '월평균';
            thAvg.colSpan = 3;
            thAvg.style.textAlign = 'center';
            thAvg.classList.add('month-start-cell');
            tr1.appendChild(thAvg);

            summaryHead.appendChild(tr1);

            const tr2 = document.createElement('tr');
            if (showMonth) {
                targetMonths.forEach(month => {
                    const hasA = monthsA.has(month);
                    const hasB = monthsB.has(month);

                    const thA = document.createElement('th');
                    thA.textContent = 'A';
                    thA.style.textAlign = 'right';
                    thA.style.fontSize = '0.75rem';
                    thA.classList.add('month-start-cell');
                    if (!hasA) {
                        thA.style.background = 'rgba(0, 0, 0, 0.2)';
                        thA.style.opacity = '0.4';
                    }
                    tr2.appendChild(thA);

                    const thB = document.createElement('th');
                    thB.textContent = 'B';
                    thB.style.textAlign = 'right';
                    thB.style.fontSize = '0.75rem';
                    if (!hasB) {
                        thB.style.background = 'rgba(0, 0, 0, 0.2)';
                        thB.style.opacity = '0.4';
                    }
                    tr2.appendChild(thB);

                    const thDiff = document.createElement('th');
                    thDiff.textContent = 'Δ';
                    thDiff.style.textAlign = 'right';
                    thDiff.style.fontSize = '0.75rem';
                    thDiff.style.background = 'rgba(255, 255, 255, 0.03)';
                    if (!hasA || !hasB) {
                        thDiff.style.background = 'rgba(0, 0, 0, 0.2)';
                        thDiff.style.opacity = '0.4';
                    }
                    tr2.appendChild(thDiff);
                });
            }

            const thTotA = document.createElement('th');
            thTotA.textContent = 'A합';
            thTotA.style.textAlign = 'right';
            thTotA.style.fontSize = '0.75rem';
            thTotA.classList.add('month-start-cell');
            tr2.appendChild(thTotA);

            const thTotB = document.createElement('th');
            thTotB.textContent = 'B합';
            thTotB.style.textAlign = 'right';
            thTotB.style.fontSize = '0.75rem';
            tr2.appendChild(thTotB);

            const thTotDiff = document.createElement('th');
            thTotDiff.textContent = 'Δ';
            thTotDiff.style.textAlign = 'right';
            thTotDiff.style.fontSize = '0.75rem';
            thTotDiff.style.background = 'rgba(255, 255, 255, 0.03)';
            tr2.appendChild(thTotDiff);

            const thAvgA = document.createElement('th');
            thAvgA.textContent = 'A평균';
            thAvgA.style.textAlign = 'right';
            thAvgA.style.fontSize = '0.75rem';
            thAvgA.classList.add('month-start-cell');
            tr2.appendChild(thAvgA);

            const thAvgB = document.createElement('th');
            thAvgB.textContent = 'B평균';
            thAvgB.style.textAlign = 'right';
            thAvgB.style.fontSize = '0.75rem';
            tr2.appendChild(thAvgB);

            const thAvgDiff = document.createElement('th');
            thAvgDiff.textContent = 'Δ';
            thAvgDiff.style.textAlign = 'right';
            thAvgDiff.style.fontSize = '0.75rem';
            thAvgDiff.style.background = 'rgba(255, 255, 255, 0.03)';
            tr2.appendChild(thAvgDiff);

            summaryHead.appendChild(tr2);

            const pivotData = {};
            const addData = (row, fileLabel) => {
                const division = showDiv ? (getDivision(row.Group) || '기타') : '전체';
                const group = showGroup ? (row.Group || '-') : '전체';
                const rawModel = row.isUnmapped ? (row['UnmappedModel'] || row['Model'] || '-') : (row.Model || '-');
                const model = showModel ? resolveSummaryModelName(rawModel, useCustomGroups) : '전체';
                const site = showSite ? (row.Site || '-') : '전체';
                const month = row.Month || '-';
                const qty = parseInt(row.Qty) || 0;

                const rowKey = `${division}||${group}||${model}||${site}`;
                if (!pivotData[rowKey]) {
                    pivotData[rowKey] = {
                        division,
                        group,
                        model,
                        site,
                        monthlyQtyA: {},
                        monthlyQtyB: {}
                    };
                }

                const targetQtyObj = fileLabel === 'A' ? pivotData[rowKey].monthlyQtyA : pivotData[rowKey].monthlyQtyB;
                if (!targetQtyObj[month]) {
                    targetQtyObj[month] = 0;
                }
                targetQtyObj[month] += qty;
            };

            filteredA.forEach(row => addData(row, 'A'));
            filteredB.forEach(row => addData(row, 'B'));

            const rowList = Object.values(pivotData);

            // Pre-calculate statistics for top highlight cards and model/group modifications
            let totalQtyA = 0;
            let totalQtyB = 0;
            let changedModelsCount = 0;
            const rawModelChanges = {};
            const modelChanges = {};
            const modelChangedSerials = {}; // displayed model -> Set of changed serials
            const groupChanges = {};
            const groupChangedSerials = {}; // group -> Set of changed serials

            // Get all unique raw models across filteredA and filteredB
            const allRawModels = new Set();
            const modelToGroupMap = {};
            [...filteredA, ...filteredB].forEach(row => {
                const rm = row.isUnmapped ? (row['UnmappedModel'] || row['Model'] || '') : (row.Model || '');
                if (rm) {
                    allRawModels.add(rm);
                    modelToGroupMap[rm] = row.Group || '-';
                }
            });

            allRawModels.forEach(rawModelName => {
                const dispModelName = showModel ? resolveSummaryModelName(rawModelName, useCustomGroups) : '전체';
                const grpName = modelToGroupMap[rawModelName] || '-';

                const modelA = filteredA.filter(row => {
                    const rowModel = row.isUnmapped ? (row['UnmappedModel'] || row['Model'] || '') : (row.Model || '');
                    return rowModel === rawModelName;
                });
                const modelB = filteredB.filter(row => {
                    const rowModel = row.isUnmapped ? (row['UnmappedModel'] || row['Model'] || '') : (row.Model || '');
                    return rowModel === rawModelName;
                });

                targetMonths.forEach(month => {
                    const monthA = modelA.filter(row => row.Month === month);
                    const monthB = modelB.filter(row => row.Month === month);

                    const countsA = {};
                    monthA.forEach(row => {
                        const prodName = row.Product || row.ProductName || '-';
                        const serial = row.Serial || '';
                        const key = `${prodName}||${serial}`;
                        countsA[key] = (countsA[key] || 0) + (parseInt(row.Qty) || 1);
                    });

                    const countsB = {};
                    monthB.forEach(row => {
                        const prodName = row.Product || row.ProductName || '-';
                        const serial = row.Serial || '';
                        const key = `${prodName}||${serial}`;
                        countsB[key] = (countsB[key] || 0) + (parseInt(row.Qty) || 1);
                    });

                    const allKeys = new Set([...Object.keys(countsA), ...Object.keys(countsB)]);
                    allKeys.forEach(key => {
                        const cntA = countsA[key] || 0;
                        const cntB = countsB[key] || 0;
                        if (cntA !== cntB) {
                            rawModelChanges[rawModelName] = true;
                            modelChanges[dispModelName] = true;
                            groupChanges[grpName] = true;
                            const parts = key.split('||');
                            const serial = parts[1];
                            if (serial) {
                                if (!modelChangedSerials[dispModelName]) {
                                    modelChangedSerials[dispModelName] = new Set();
                                }
                                modelChangedSerials[dispModelName].add(serial);
                                if (!groupChangedSerials[grpName]) {
                                    groupChangedSerials[grpName] = new Set();
                                }
                                groupChangedSerials[grpName].add(serial);
                            }
                        }
                    });
                });
            });

            // Calculate total quantities for A and B stats cards
            rowList.forEach(item => {
                let rowSumA = 0;
                let rowSumB = 0;
                targetMonths.forEach(month => {
                    rowSumA += item.monthlyQtyA[month] || 0;
                    rowSumB += item.monthlyQtyB[month] || 0;
                });
                totalQtyA += rowSumA;
                totalQtyB += rowSumB;
            });

            // Count unique changed raw models
            changedModelsCount = Object.keys(rawModelChanges).length;

            // Save filtered lists globally for dblclick popup use
            window.lastFilteredA = filteredA;
            window.lastFilteredB = filteredB;

            // Filter rowList if 'show changes only' is checked
            const showChangesOnly = document.getElementById('compare-changes-only') && document.getElementById('compare-changes-only').checked;
            let displayRowList = [...rowList];
            if (showChangesOnly) {
                displayRowList = displayRowList.filter(item => showModel ? modelChanges[item.model] : groupChanges[item.group]);
            }

            // Render stats cards
            const netDelta = totalQtyB - totalQtyA;
            let netDeltaText = `${netDelta.toLocaleString()}대`;
            if (netDelta > 0) netDeltaText = `+${netDeltaText}`;

            document.getElementById('compare-stat-qty-a').textContent = `${totalQtyA.toLocaleString()}대`;
            document.getElementById('compare-stat-qty-b').textContent = `${totalQtyB.toLocaleString()}대`;
            
            const deltaEl = document.getElementById('compare-stat-delta');
            deltaEl.textContent = netDeltaText;
            if (netDelta > 0) {
                deltaEl.style.color = '#10b981';
            } else if (netDelta < 0) {
                deltaEl.style.color = '#ef4444';
            } else {
                deltaEl.style.color = 'var(--text-primary)';
            }
            document.getElementById('compare-stat-changed-models').textContent = `${changedModelsCount}개 기종`;
            document.getElementById('compare-summary-cards').style.display = 'flex';

            displayRowList.sort((a, b) => {
                const divComp = a.division.localeCompare(b.division, 'ko');
                if (divComp !== 0) return divComp;
                
                const grpComp = a.group.localeCompare(b.group, 'ko');
                if (grpComp !== 0) return grpComp;
                
                const modelComp = a.model.localeCompare(b.model, 'ko');
                if (modelComp !== 0) return modelComp;
                
                return a.site.localeCompare(b.site, 'ko');
            });

            // Keep custom sorting if comparison row keys are the same, while always applying fresh monthlyQtyA/B
            const currentKeys = displayRowList.map(item => `${item.division}||${item.group}||${item.model}||${item.site}`).join('##');
            if (window.lastComparisonKeys === currentKeys && window.currentComparisonRows) {
                displayRowList = window.currentComparisonRows.map(oldRow => {
                    const k = `${oldRow.division}||${oldRow.group}||${oldRow.model}||${oldRow.site}`;
                    return pivotData[k] || oldRow;
                });
                window.currentComparisonRows = displayRowList;
            } else {
                window.currentComparisonRows = displayRowList;
                window.lastComparisonKeys = currentKeys;
            }

            let i = 0;
            while (i < displayRowList.length) {
                let j = i;
                while (j < displayRowList.length && displayRowList[j].division === displayRowList[i].division) {
                    j++;
                }
                const divCount = j - i;
                
                let k = i;
                while (k < j) {
                    let l = k;
                    while (l < j && displayRowList[l].group === displayRowList[k].group) {
                        l++;
                    }
                    const grpCount = l - k;
                    
                    displayRowList[k].grpSpan = grpCount;
                    for (let m = k + 1; m < l; m++) {
                        displayRowList[m].grpSpan = 0;
                    }
                    
                    let n = k;
                    while (n < l) {
                        let p = n;
                        while (p < l && displayRowList[p].model === displayRowList[n].model) {
                            p++;
                        }
                        const modelCount = p - n;
                        
                        displayRowList[n].modelSpan = modelCount;
                        for (let m = n + 1; m < p; m++) {
                            displayRowList[m].modelSpan = 0;
                        }
                        n = p;
                    }
                    
                    k = l;
                }
                
                displayRowList[i].divSpan = divCount;
                for (let m = i + 1; m < j; m++) {
                    displayRowList[m].divSpan = 0;
                }
                
                i = j;
            }

            displayRowList.forEach((item, idx) => {
                const tr = document.createElement('tr');

                const isLastRow = (idx === displayRowList.length - 1);
                const nextItem = isLastRow ? null : displayRowList[idx + 1];
                const isGroupLast = isLastRow || (nextItem && nextItem.grpSpan > 0);
                const isModelLast = isLastRow || (nextItem && nextItem.modelSpan > 0);

                // Move buttons cell
                const tdSort = document.createElement('td');
                tdSort.style.textAlign = 'center';
                tdSort.style.verticalAlign = 'middle';
                
                const btnContainer = document.createElement('div');
                btnContainer.style.display = 'flex';
                btnContainer.style.gap = '4px';
                btnContainer.style.justifyContent = 'center';
                
                const btnUp = document.createElement('button');
                btnUp.className = 'row-move-btn';
                btnUp.textContent = '▲';
                btnUp.title = '위로 이동';
                btnUp.onclick = (e) => {
                    e.stopPropagation();
                    moveRow(idx, -1, 'comparison');
                };
                
                const btnDown = document.createElement('button');
                btnDown.className = 'row-move-btn';
                btnDown.textContent = '▼';
                btnDown.title = '아래로 이동';
                btnDown.onclick = (e) => {
                    e.stopPropagation();
                    moveRow(idx, 1, 'comparison');
                };
                
                btnContainer.appendChild(btnUp);
                btnContainer.appendChild(btnDown);
                tdSort.appendChild(btnContainer);
                
                if (isGroupLast) {
                    tdSort.classList.add('border-bottom-thick');
                } else if (isModelLast) {
                    tdSort.classList.add('border-bottom-medium');
                }
                tr.appendChild(tdSort);

                if (activeDimCount === 0) {
                    const tdAll = document.createElement('td');
                    tdAll.textContent = '전체 합계';
                    tdAll.style.textAlign = 'center';
                    tdAll.style.fontWeight = 'bold';
                    tdAll.classList.add('border-bottom-thick');
                    tr.appendChild(tdAll);
                } else {
                    if (showDiv && item.divSpan > 0) {
                        const tdDiv = document.createElement('td');
                        tdDiv.textContent = item.division;
                        tdDiv.rowSpan = item.divSpan;
                        tdDiv.style.textAlign = 'center';
                        tdDiv.style.fontWeight = 'bold';
                        tdDiv.style.background = 'var(--surface-hover)';
                        tdDiv.style.borderRight = '1px solid var(--border-color)';
                        tdDiv.classList.add('border-bottom-thick');
                        tr.appendChild(tdDiv);
                    }

                    if (showGroup && item.grpSpan > 0) {
                        const tdGroup = document.createElement('td');
                        tdGroup.textContent = item.group;
                        tdGroup.rowSpan = item.grpSpan;
                        tdGroup.style.fontWeight = showModel ? '500' : '600';
                        tdGroup.style.background = 'rgba(255, 255, 255, 0.02)';
                        tdGroup.style.borderRight = '1px solid var(--border-color)';
                        tdGroup.classList.add('border-bottom-thick');

                        if (!showModel && groupChanges[item.group]) {
                            const dot = document.createElement('span');
                            dot.innerHTML = '● ';
                            dot.style.color = '#f59e0b';
                            dot.style.marginRight = '6px';

                            const serialsSet = groupChangedSerials[item.group];
                            const serialsList = serialsSet ? Array.from(serialsSet).join(', ') : '';
                            const titleText = serialsList
                                ? `클릭/더블클릭하여 [${item.group}] 전체 변동 상세 내역 보기 (변동 S/O: ${serialsList})`
                                : `클릭/더블클릭하여 [${item.group}] 전체 변동 상세 내역 보기`;

                            dot.title = titleText;
                            tdGroup.prepend(dot);
                            tdGroup.style.cursor = 'pointer';
                            tdGroup.title = titleText;
                            tdGroup.addEventListener('click', () => {
                                showCompareDetail(item.group, null, 'group');
                            });
                            tdGroup.addEventListener('dblclick', () => {
                                showCompareDetail(item.group, null, 'group');
                            });
                        }

                        tr.appendChild(tdGroup);
                    }

                    if (showModel && item.modelSpan > 0) {
                        const tdModel = document.createElement('td');
                        tdModel.textContent = item.model;
                        tdModel.rowSpan = item.modelSpan;
                        tdModel.style.fontWeight = '500';
                        tdModel.style.background = 'rgba(255, 255, 255, 0.01)';
                        tdModel.style.borderRight = '1px solid var(--border-color)';
                        
                        const endIdx = idx + item.modelSpan - 1;
                        const endItemNext = (endIdx === displayRowList.length - 1) ? null : displayRowList[endIdx + 1];
                        const isModelEndGroupLast = (endIdx === displayRowList.length - 1) || (endItemNext && endItemNext.grpSpan > 0);
                        
                        if (isModelEndGroupLast) {
                            tdModel.classList.add('border-bottom-thick');
                        } else {
                            tdModel.classList.add('border-bottom-medium');
                        }
                        
                        if (modelChanges[item.model]) {
                            const dot = document.createElement('span');
                            dot.innerHTML = '● ';
                            dot.style.color = '#f59e0b';
                            dot.style.marginRight = '6px';
                            
                            const serialsSet = modelChangedSerials[item.model];
                            const serialsList = serialsSet ? Array.from(serialsSet).join(', ') : '';
                            const titleText = serialsList 
                                ? `클릭/더블클릭하여 전체 변동 상세 내역 보기 (변동 S/O: ${serialsList})`
                                : '클릭/더블클릭하여 전체 변동 상세 내역 보기';
                            
                            dot.title = titleText;
                            tdModel.prepend(dot);
                            
                            tdModel.style.cursor = 'pointer';
                            tdModel.title = titleText;
                            tdModel.addEventListener('click', () => {
                                showCompareDetail(item.model, null, 'model');
                            });
                            tdModel.addEventListener('dblclick', () => {
                                showCompareDetail(item.model, null, 'model');
                            });
                        }
                        tr.appendChild(tdModel);
                    }

                    if (showSite) {
                        const tdSite = document.createElement('td');
                        tdSite.textContent = item.site;
                        tdSite.style.textAlign = 'center';
                        if (isGroupLast) {
                            tdSite.classList.add('border-bottom-thick');
                        } else if (isModelLast) {
                            tdSite.classList.add('border-bottom-medium');
                        }
                        tr.appendChild(tdSite);
                    }
                }

                let rowSumA = 0;
                let rowSumB = 0;
                const detailTarget = showModel ? item.model : item.group;
                const detailMode = showModel ? 'model' : 'group';

                targetMonths.forEach(month => {
                    const hasA = monthsA.has(month);
                    const hasB = monthsB.has(month);

                    const qtyA = item.monthlyQtyA[month] || 0;
                    const qtyB = item.monthlyQtyB[month] || 0;
                    const diff = qtyB - qtyA;

                    rowSumA += qtyA;
                    rowSumB += qtyB;

                    if (showMonth) {
                        const tdA = document.createElement('td');
                        tdA.style.textAlign = 'right';
                        tdA.classList.add('month-start-cell');
                        tdA.classList.add('month-cell');
                        if (isGroupLast) {
                            tdA.classList.add('border-bottom-thick');
                        } else if (isModelLast) {
                            tdA.classList.add('border-bottom-medium');
                        }
                        if (!hasA) {
                            tdA.textContent = '-';
                            tdA.style.background = 'rgba(0, 0, 0, 0.1)';
                            tdA.style.opacity = '0.3';
                            tdA.style.backgroundImage = 'repeating-linear-gradient(45deg, rgba(255,255,255,0.03), rgba(255,255,255,0.03) 4px, transparent 4px, transparent 8px)';
                        } else {
                            tdA.textContent = qtyA > 0 ? qtyA.toLocaleString() : '-';
                            if (qtyA === 0) tdA.style.opacity = '0.5';
                        }
                        tr.appendChild(tdA);

                        const tdB = document.createElement('td');
                        tdB.style.textAlign = 'right';
                        tdB.classList.add('month-cell');
                        if (isGroupLast) {
                            tdB.classList.add('border-bottom-thick');
                        } else if (isModelLast) {
                            tdB.classList.add('border-bottom-medium');
                        }
                        if (!hasB) {
                            tdB.textContent = '-';
                            tdB.style.background = 'rgba(0, 0, 0, 0.1)';
                            tdB.style.opacity = '0.3';
                            tdB.style.backgroundImage = 'repeating-linear-gradient(45deg, rgba(255,255,255,0.03), rgba(255,255,255,0.03) 4px, transparent 4px, transparent 8px)';
                        } else {
                            tdB.textContent = qtyB > 0 ? qtyB.toLocaleString() : '-';
                            if (qtyB === 0) tdB.style.opacity = '0.5';
                        }
                        tr.appendChild(tdB);

                        const tdDiff = document.createElement('td');
                        tdDiff.style.textAlign = 'right';
                        tdDiff.style.fontWeight = 'bold';
                        tdDiff.classList.add('month-cell');
                        if (isGroupLast) {
                            tdDiff.classList.add('border-bottom-thick');
                        } else if (isModelLast) {
                            tdDiff.classList.add('border-bottom-medium');
                        }
                        if (!hasA || !hasB) {
                            tdDiff.textContent = '-';
                            tdDiff.style.background = 'rgba(0, 0, 0, 0.1)';
                            tdDiff.style.opacity = '0.3';
                            tdDiff.style.backgroundImage = 'repeating-linear-gradient(45deg, rgba(255,255,255,0.03), rgba(255,255,255,0.03) 4px, transparent 4px, transparent 8px)';
                        } else {
                            if (diff > 0) {
                                tdDiff.textContent = `+${diff.toLocaleString()}`;
                                tdDiff.style.color = '#10b981';
                                tdDiff.style.background = 'rgba(16, 185, 129, 0.15)';
                                tdDiff.classList.add('clickable-diff-cell');
                                tdDiff.title = `클릭하여 [${detailTarget}] ${month} 변동 상세 내역만 보기 (+${diff.toLocaleString()}대)`;
                                tdDiff.onclick = (e) => { e.stopPropagation(); showCompareDetail(detailTarget, month, detailMode); };
                                tdDiff.ondblclick = (e) => { e.stopPropagation(); showCompareDetail(detailTarget, month, detailMode); };
                            } else if (diff < 0) {
                                tdDiff.textContent = diff.toLocaleString();
                                tdDiff.style.color = '#ef4444';
                                tdDiff.style.background = 'rgba(239, 68, 68, 0.12)';
                                tdDiff.classList.add('clickable-diff-cell');
                                tdDiff.title = `클릭하여 [${detailTarget}] ${month} 변동 상세 내역만 보기 (${diff.toLocaleString()}대)`;
                                tdDiff.onclick = (e) => { e.stopPropagation(); showCompareDetail(detailTarget, month, detailMode); };
                                tdDiff.ondblclick = (e) => { e.stopPropagation(); showCompareDetail(detailTarget, month, detailMode); };
                            } else {
                                tdDiff.textContent = '-';
                                tdDiff.style.color = 'var(--text-secondary)';
                                tdDiff.style.opacity = '0.3';
                                tdDiff.style.background = 'rgba(255, 255, 255, 0.02)';
                            }
                        }

                        if (diff !== 0) {
                            tdA.classList.add('clickable-diff-cell');
                            tdA.title = `클릭하여 [${detailTarget}] ${month} 변동 상세 내역만 보기`;
                            tdA.onclick = (e) => { e.stopPropagation(); showCompareDetail(detailTarget, month, detailMode); };
                            
                            tdB.classList.add('clickable-diff-cell');
                            tdB.title = `클릭하여 [${detailTarget}] ${month} 변동 상세 내역만 보기`;
                            tdB.onclick = (e) => { e.stopPropagation(); showCompareDetail(detailTarget, month, detailMode); };
                        }

                        tr.appendChild(tdDiff);
                    }
                });

                const tdTotValA = document.createElement('td');
                tdTotValA.textContent = rowSumA > 0 ? rowSumA.toLocaleString() : '-';
                tdTotValA.style.textAlign = 'right';
                tdTotValA.style.fontWeight = '500';
                tdTotValA.classList.add('month-start-cell');
                tdTotValA.classList.add('total-cell');
                if (isGroupLast) {
                    tdTotValA.classList.add('border-bottom-thick');
                } else if (isModelLast) {
                    tdTotValA.classList.add('border-bottom-medium');
                }
                tr.appendChild(tdTotValA);

                const tdTotValB = document.createElement('td');
                tdTotValB.textContent = rowSumB > 0 ? rowSumB.toLocaleString() : '-';
                tdTotValB.style.textAlign = 'right';
                tdTotValB.style.fontWeight = '500';
                tdTotValB.classList.add('total-cell');
                if (isGroupLast) {
                    tdTotValB.classList.add('border-bottom-thick');
                } else if (isModelLast) {
                    tdTotValB.classList.add('border-bottom-medium');
                }
                tr.appendChild(tdTotValB);

                const tdTotValDiff = document.createElement('td');
                const rowDiff = rowSumB - rowSumA;
                if (rowDiff > 0) {
                    tdTotValDiff.textContent = `+${rowDiff.toLocaleString()}`;
                    tdTotValDiff.style.color = '#10b981';
                    tdTotValDiff.style.background = 'rgba(16, 185, 129, 0.18)';
                } else if (rowDiff < 0) {
                    tdTotValDiff.textContent = rowDiff.toLocaleString();
                    tdTotValDiff.style.color = '#ef4444';
                    tdTotValDiff.style.background = 'rgba(239, 68, 68, 0.15)';
                } else {
                    tdTotValDiff.textContent = '-';
                    tdTotValDiff.style.color = 'var(--text-secondary)';
                    tdTotValDiff.style.opacity = '0.3';
                    tdTotValDiff.style.background = 'rgba(255, 255, 255, 0.02)';
                }
                tdTotValDiff.style.textAlign = 'right';
                tdTotValDiff.style.fontWeight = 'bold';
                tdTotValDiff.classList.add('total-cell');
                if (isGroupLast) {
                    tdTotValDiff.classList.add('border-bottom-thick');
                } else if (isModelLast) {
                    tdTotValDiff.classList.add('border-bottom-medium');
                }
                tr.appendChild(tdTotValDiff);

                // Monthly Average Cells (A평균, B평균, Δ) - 소수점 첫째자리
                const avgA = countMonthsA > 0 ? (rowSumA / countMonthsA) : 0;
                const avgB = countMonthsB > 0 ? (rowSumB / countMonthsB) : 0;
                const dispAvgA = Number(avgA.toFixed(1));
                const dispAvgB = Number(avgB.toFixed(1));
                const avgDiff = Number((dispAvgB - dispAvgA).toFixed(1));

                const tdAvgValA = document.createElement('td');
                tdAvgValA.textContent = (rowSumA > 0 && countMonthsA > 0) ? avgA.toFixed(1) : '-';
                tdAvgValA.style.textAlign = 'right';
                tdAvgValA.style.fontWeight = '500';
                tdAvgValA.style.color = 'var(--accent-color)';
                tdAvgValA.classList.add('month-start-cell');
                tdAvgValA.classList.add('total-cell');
                if (isGroupLast) {
                    tdAvgValA.classList.add('border-bottom-thick');
                } else if (isModelLast) {
                    tdAvgValA.classList.add('border-bottom-medium');
                }
                tr.appendChild(tdAvgValA);

                const tdAvgValB = document.createElement('td');
                tdAvgValB.textContent = (rowSumB > 0 && countMonthsB > 0) ? avgB.toFixed(1) : '-';
                tdAvgValB.style.textAlign = 'right';
                tdAvgValB.style.fontWeight = '500';
                tdAvgValB.style.color = 'var(--accent-color)';
                tdAvgValB.classList.add('total-cell');
                if (isGroupLast) {
                    tdAvgValB.classList.add('border-bottom-thick');
                } else if (isModelLast) {
                    tdAvgValB.classList.add('border-bottom-medium');
                }
                tr.appendChild(tdAvgValB);

                const tdAvgValDiff = document.createElement('td');
                if (avgDiff > 0) {
                    tdAvgValDiff.textContent = `+${avgDiff.toFixed(1)}`;
                    tdAvgValDiff.style.color = '#10b981';
                    tdAvgValDiff.style.background = 'rgba(16, 185, 129, 0.15)';
                } else if (avgDiff < 0) {
                    tdAvgValDiff.textContent = avgDiff.toFixed(1);
                    tdAvgValDiff.style.color = '#ef4444';
                    tdAvgValDiff.style.background = 'rgba(239, 68, 68, 0.12)';
                } else {
                    tdAvgValDiff.textContent = '-';
                    tdAvgValDiff.style.color = 'var(--text-secondary)';
                    tdAvgValDiff.style.opacity = '0.3';
                    tdAvgValDiff.style.background = 'rgba(255, 255, 255, 0.02)';
                }
                tdAvgValDiff.style.textAlign = 'right';
                tdAvgValDiff.style.fontWeight = 'bold';
                tdAvgValDiff.classList.add('total-cell');
                if (isGroupLast) {
                    tdAvgValDiff.classList.add('border-bottom-thick');
                } else if (isModelLast) {
                    tdAvgValDiff.classList.add('border-bottom-medium');
                }
                tr.appendChild(tdAvgValDiff);

                summaryBody.appendChild(tr);
            });

            // Grand Total Row
            if (displayRowList.length > 0) {
                const trTotal = document.createElement('tr');
                trTotal.style.fontWeight = 'bold';
                trTotal.style.background = 'rgba(59, 130, 246, 0.08)';
                trTotal.style.borderTop = '2px double var(--border-color)';
                trTotal.style.borderBottom = '2px double var(--border-color)';
                
                const tdLabel = document.createElement('td');
                tdLabel.textContent = '합계';
                tdLabel.colSpan = 1 + (activeDimCount || 1);
                tdLabel.style.textAlign = 'center';
                tdLabel.style.background = 'var(--surface-hover)';
                trTotal.appendChild(tdLabel);

                let grandSumA = 0;
                let grandSumB = 0;

                targetMonths.forEach(month => {
                    const hasA = monthsA.has(month);
                    const hasB = monthsB.has(month);

                    let monthlyTotalA = 0;
                    let monthlyTotalB = 0;

                    displayRowList.forEach(item => {
                        monthlyTotalA += item.monthlyQtyA[month] || 0;
                        monthlyTotalB += item.monthlyQtyB[month] || 0;
                    });

                    grandSumA += monthlyTotalA;
                    grandSumB += monthlyTotalB;

                    if (showMonth) {
                        const diff = monthlyTotalB - monthlyTotalA;

                        const tdTotalA = document.createElement('td');
                        tdTotalA.style.textAlign = 'right';
                        tdTotalA.classList.add('month-start-cell');
                        tdTotalA.classList.add('month-cell');
                        if (!hasA) {
                            tdTotalA.textContent = '-';
                            tdTotalA.style.background = 'rgba(0, 0, 0, 0.1)';
                            tdTotalA.style.opacity = '0.3';
                        } else {
                            tdTotalA.textContent = monthlyTotalA > 0 ? monthlyTotalA.toLocaleString() : '-';
                        }
                        trTotal.appendChild(tdTotalA);

                        const tdTotalB = document.createElement('td');
                        tdTotalB.style.textAlign = 'right';
                        tdTotalB.classList.add('month-cell');
                        if (!hasB) {
                            tdTotalB.textContent = '-';
                            tdTotalB.style.background = 'rgba(0, 0, 0, 0.1)';
                            tdTotalB.style.opacity = '0.3';
                        } else {
                            tdTotalB.textContent = monthlyTotalB > 0 ? monthlyTotalB.toLocaleString() : '-';
                        }
                        trTotal.appendChild(tdTotalB);

                        const tdTotalDiff = document.createElement('td');
                        tdTotalDiff.style.textAlign = 'right';
                        tdTotalDiff.style.fontWeight = 'bold';
                        tdTotalDiff.classList.add('month-cell');
                        if (!hasA || !hasB) {
                            tdTotalDiff.textContent = '-';
                            tdTotalDiff.style.background = 'rgba(0, 0, 0, 0.1)';
                            tdTotalDiff.style.opacity = '0.3';
                        } else {
                            if (diff > 0) {
                                tdTotalDiff.textContent = `+${diff.toLocaleString()}`;
                                tdTotalDiff.style.color = '#10b981';
                                tdTotalDiff.style.background = 'rgba(16, 185, 129, 0.15)';
                            } else if (diff < 0) {
                                tdTotalDiff.textContent = diff.toLocaleString();
                                tdTotalDiff.style.color = '#ef4444';
                                tdTotalDiff.style.background = 'rgba(239, 68, 68, 0.12)';
                            } else {
                                tdTotalDiff.textContent = '-';
                                tdTotalDiff.style.color = 'var(--text-secondary)';
                                tdTotalDiff.style.opacity = '0.3';
                                tdTotalDiff.style.background = 'rgba(255, 255, 255, 0.02)';
                            }
                        }
                        trTotal.appendChild(tdTotalDiff);
                    }
                });

                const tdGrandA = document.createElement('td');
                tdGrandA.textContent = grandSumA > 0 ? grandSumA.toLocaleString() : '-';
                tdGrandA.style.textAlign = 'right';
                tdGrandA.style.color = 'var(--success)';
                tdGrandA.classList.add('month-start-cell');
                tdGrandA.classList.add('total-cell');
                trTotal.appendChild(tdGrandA);

                const tdGrandB = document.createElement('td');
                tdGrandB.textContent = grandSumB > 0 ? grandSumB.toLocaleString() : '-';
                tdGrandB.style.textAlign = 'right';
                tdGrandB.style.color = 'var(--success)';
                tdGrandB.classList.add('total-cell');
                trTotal.appendChild(tdGrandB);

                const tdGrandDiff = document.createElement('td');
                const diffGrand = grandSumB - grandSumA;
                if (diffGrand > 0) {
                    tdGrandDiff.textContent = `+${diffGrand.toLocaleString()}`;
                    tdGrandDiff.style.color = '#10b981';
                    tdGrandDiff.style.background = 'rgba(16, 185, 129, 0.18)';
                } else if (diffGrand < 0) {
                    tdGrandDiff.textContent = diffGrand.toLocaleString();
                    tdGrandDiff.style.color = '#ef4444';
                    tdGrandDiff.style.background = 'rgba(239, 68, 68, 0.15)';
                } else {
                    tdGrandDiff.textContent = '-';
                    tdGrandDiff.style.color = 'var(--text-secondary)';
                    tdGrandDiff.style.opacity = '0.3';
                    tdGrandDiff.style.background = 'rgba(255, 255, 255, 0.02)';
                }
                tdGrandDiff.style.textAlign = 'right';
                tdGrandDiff.style.fontWeight = 'bold';
                tdGrandDiff.classList.add('total-cell');
                trTotal.appendChild(tdGrandDiff);

                // Grand Monthly Average Cells (A평균, B평균, Δ)
                const grandAvgA = countMonthsA > 0 ? (grandSumA / countMonthsA) : 0;
                const grandAvgB = countMonthsB > 0 ? (grandSumB / countMonthsB) : 0;
                const dispGrandAvgA = Number(grandAvgA.toFixed(1));
                const dispGrandAvgB = Number(grandAvgB.toFixed(1));
                const grandAvgDiff = Number((dispGrandAvgB - dispGrandAvgA).toFixed(1));

                const tdGrandAvgA = document.createElement('td');
                tdGrandAvgA.textContent = (grandSumA > 0 && countMonthsA > 0) ? grandAvgA.toFixed(1) : '-';
                tdGrandAvgA.style.textAlign = 'right';
                tdGrandAvgA.style.color = 'var(--accent-color)';
                tdGrandAvgA.classList.add('month-start-cell');
                tdGrandAvgA.classList.add('total-cell');
                trTotal.appendChild(tdGrandAvgA);

                const tdGrandAvgB = document.createElement('td');
                tdGrandAvgB.textContent = (grandSumB > 0 && countMonthsB > 0) ? grandAvgB.toFixed(1) : '-';
                tdGrandAvgB.style.textAlign = 'right';
                tdGrandAvgB.style.color = 'var(--accent-color)';
                tdGrandAvgB.classList.add('total-cell');
                trTotal.appendChild(tdGrandAvgB);

                const tdGrandAvgDiff = document.createElement('td');
                if (grandAvgDiff > 0) {
                    tdGrandAvgDiff.textContent = `+${grandAvgDiff.toFixed(1)}`;
                    tdGrandAvgDiff.style.color = '#10b981';
                    tdGrandAvgDiff.style.background = 'rgba(16, 185, 129, 0.18)';
                } else if (grandAvgDiff < 0) {
                    tdGrandAvgDiff.textContent = grandAvgDiff.toFixed(1);
                    tdGrandAvgDiff.style.color = '#ef4444';
                    tdGrandAvgDiff.style.background = 'rgba(239, 68, 68, 0.15)';
                } else {
                    tdGrandAvgDiff.textContent = '-';
                    tdGrandAvgDiff.style.color = 'var(--text-secondary)';
                    tdGrandAvgDiff.style.opacity = '0.3';
                    tdGrandDiff.style.background = 'rgba(255, 255, 255, 0.02)';
                }
                tdGrandAvgDiff.style.textAlign = 'right';
                tdGrandAvgDiff.style.fontWeight = 'bold';
                tdGrandAvgDiff.classList.add('total-cell');
                trTotal.appendChild(tdGrandAvgDiff);

                summaryBody.appendChild(trTotal);
            }
        }

        function showCompareDetail(modelName, selectedMonth = null, mode = 'model') {
            const listA = window.lastFilteredA || [];
            const listB = window.lastFilteredB || [];
            const intersectionOnly = document.getElementById('compare-intersection-only') && document.getElementById('compare-intersection-only').checked;
            const { useCustomGroups } = getSummaryViewOptions();

            const matchTarget = (row) => {
                if (mode === 'group') {
                    return (row.Group || '-') === modelName;
                }
                const rowModel = row.isUnmapped ? (row['UnmappedModel'] || row['Model'] || '') : (row.Model || '');
                const resolved = resolveSummaryModelName(rowModel, useCustomGroups);
                return rowModel === modelName || resolved === modelName;
            };

            // Filter entries belonging to this model / custom group / group
            const modelA = listA.filter(matchTarget);
            const modelB = listB.filter(matchTarget);

            // Get unique months from both lists
            const monthsA = new Set();
            listA.forEach(row => { if (row.Month) monthsA.add(row.Month); });
            const monthsB = new Set();
            listB.forEach(row => { if (row.Month) monthsB.add(row.Month); });

            const allMonths = new Set([...monthsA, ...monthsB]);
            const sorter = getChronologicalMonthSorter(Array.from(allMonths));

            const sortedMonthsA = sorter.sort(Array.from(monthsA));
            const sortedMonthsB = sorter.sort(Array.from(monthsB));
            const sortedAll = sorter.sort(Array.from(allMonths));

            let targetMonths = [];
            if (selectedMonth) {
                targetMonths = [selectedMonth];
            } else if (intersectionOnly) {
                targetMonths = sortedMonthsA.filter(m => monthsB.has(m));
            } else {
                if (sortedMonthsB.length > 0) {
                    const minBChrono = sorter.getChronoVal(sortedMonthsB[0]);
                    targetMonths = sortedAll.filter(m => {
                        // A에만 있고 B에는 없는 과거 월(삭제로 뜬 경우)은 분석에서 제외
                        if (monthsA.has(m) && !monthsB.has(m)) {
                            if (sorter.getChronoVal(m) < minBChrono) {
                                return false;
                            }
                        }
                        return true;
                    });
                } else {
                    targetMonths = sortedAll;
                }
            }

            const modal = document.getElementById('compare-detail-overlay');
            const titleEl = document.getElementById('compare-detail-title');
            const bodyEl = document.getElementById('compare-detail-body');

            if (selectedMonth) {
                titleEl.innerHTML = `🔍 <b>[${modelName}] ${selectedMonth}</b> 계획 변동 상세 내역`;
            } else {
                titleEl.innerHTML = `🔍 <b>[${modelName}] 전체</b> 계획 변동 상세 내역`;
            }
            bodyEl.innerHTML = '';

            let hasAnyChange = false;

            targetMonths.forEach(month => {
                const monthA = modelA.filter(row => row.Month === month);
                const monthB = modelB.filter(row => row.Month === month);

                // Count items in A
                const countsA = {};
                monthA.forEach(row => {
                    const prodName = row.Product || row.ProductName || '-';
                    const serial = row.Serial || '';
                    const key = `${prodName}||${serial}`;
                    countsA[key] = (countsA[key] || 0) + (parseInt(row.Qty) || 1);
                });

                // Count items in B
                const countsB = {};
                monthB.forEach(row => {
                    const prodName = row.Product || row.ProductName || '-';
                    const serial = row.Serial || '';
                    const key = `${prodName}||${serial}`;
                    countsB[key] = (countsB[key] || 0) + (parseInt(row.Qty) || 1);
                });

                const allKeys = new Set([...Object.keys(countsA), ...Object.keys(countsB)]);
                const added = [];
                const deleted = [];

                allKeys.forEach(key => {
                    const cntA = countsA[key] || 0;
                    const cntB = countsB[key] || 0;
                    const diff = cntB - cntA;

                    const parts = key.split('||');
                    const prodName = parts[0];
                    const serial = parts[1];
                    
                    let cleanProdName = prodName;
                    let badgeHtml = '';
                    if (prodName.includes('(🔗확정결합)')) {
                        cleanProdName = prodName.replace('(🔗확정결합)', '').trim();
                        badgeHtml = `<span style="font-size:0.75rem; background:rgba(16, 185, 129, 0.15); color:#10b981; border:1px solid rgba(16, 185, 129, 0.3); padding:2px 6px; border-radius:4px; margin-left:4px; font-weight:600;" title="SAP 품명과 계획 품명이 일치하거나 호환되어 확정된 결합 정보입니다.">🔗 확정결합</span>`;
                    } else if (prodName.includes('(🔗추정결합)')) {
                        cleanProdName = prodName.replace('(🔗추정결합)', '').trim();
                        badgeHtml = `<span style="font-size:0.75rem; background:rgba(245, 158, 11, 0.15); color:#f59e0b; border:1px dashed rgba(245, 158, 11, 0.5); padding:2px 6px; border-radius:4px; margin-left:4px; font-weight:600;" title="MPS 계획 품명과 SAP 품명이 달라 알고리즘이 추정한 결합입니다. 표시 품번은 실제 SAP 오더 기준입니다.">🔗 추정결합</span>`;
                    } else if (/\(🔗월변경 [^)]*\)/.test(prodName)) {
                        const mm = prodName.match(/\(🔗월변경 ([^)]*)\)/);
                        cleanProdName = prodName.replace(/\(🔗월변경 [^)]*\)/, '').trim();
                        badgeHtml = `<span style="font-size:0.75rem; background:rgba(139, 92, 246, 0.15); color:#8b5cf6; border:1px dashed rgba(139, 92, 246, 0.5); padding:2px 6px; border-radius:4px; margin-left:4px; font-weight:600;" title="MPS 계획 월과 SAP 생산월이 달라(계획 등록 후 SAP에서 당겨지거나 밀림) 같은 품번의 SAP 호기를 붙였습니다.">🔗 월변경 ${escapeHtmlText(mm ? mm[1] : '')}</span>`;
                    } else if (prodName.includes('(🔗결합)')) {
                        cleanProdName = prodName.replace('(🔗결합)', '').trim();
                        badgeHtml = `<span style="font-size:0.75rem; background:rgba(59, 130, 246, 0.15); color:var(--accent-color); border:1px solid rgba(59, 130, 246, 0.3); padding:2px 6px; border-radius:4px; margin-left:4px; font-weight:600;">🔗 결합</span>`;
                    }

                    const formatItem = serial 
                        ? `${cleanProdName} ${badgeHtml} <span style="font-size:0.8rem; background:rgba(59,130,246,0.15); color:var(--accent-color); padding:2px 6px; border-radius:4px; margin-left:6px; font-family:monospace;">S/O: ${serial}</span>` 
                        : `${cleanProdName} ${badgeHtml}`;

                    if (diff > 0) {
                        added.push({ text: formatItem, qty: diff });
                    } else if (diff < 0) {
                        deleted.push({ text: formatItem, qty: Math.abs(diff) });
                    }
                });

                if (added.length > 0 || deleted.length > 0) {
                    hasAnyChange = true;

                    // Create UI section for this month
                    const monthSec = document.createElement('div');
                    monthSec.style.marginBottom = '1.2rem';
                    monthSec.style.border = '1px solid var(--border-color)';
                    monthSec.style.borderRadius = '8px';
                    monthSec.style.overflow = 'hidden';
                    monthSec.style.flexShrink = '0';

                    const monthHeader = document.createElement('div');
                    monthHeader.textContent = `📅 ${month}`;
                    monthHeader.style.background = 'var(--surface-hover)';
                    monthHeader.style.padding = '0.5rem 0.8rem';
                    monthHeader.style.fontWeight = 'bold';
                    monthHeader.style.borderBottom = '1px solid var(--border-color)';
                    monthHeader.style.display = 'flex';
                    monthHeader.style.justifyContent = 'space-between';
                    monthHeader.style.alignItems = 'center';
                    
                    const changeSum = added.reduce((sum, item) => sum + item.qty, 0) - deleted.reduce((sum, item) => sum + item.qty, 0);
                    let changeSumText = '';
                    if (changeSum > 0) changeSumText = `+${changeSum}대`;
                    else if (changeSum < 0) changeSumText = `${changeSum}대`;
                    else changeSumText = '순변동 없음';
                    
                    const badge = document.createElement('span');
                    badge.textContent = changeSumText;
                    badge.style.fontSize = '0.75rem';
                    badge.style.padding = '2px 8px';
                    badge.style.borderRadius = '20px';
                    if (changeSum > 0) {
                        badge.style.background = 'rgba(16, 185, 129, 0.2)';
                        badge.style.color = 'var(--success)';
                    } else if (changeSum < 0) {
                        badge.style.background = 'rgba(239, 68, 68, 0.2)';
                        badge.style.color = 'var(--danger)';
                    } else {
                        badge.style.background = 'var(--surface-color)';
                        badge.style.color = 'var(--text-secondary)';
                    }
                    monthHeader.appendChild(badge);
                    monthSec.appendChild(monthHeader);

                    const monthBody = document.createElement('div');
                    monthBody.style.padding = '0.8rem';
                    monthBody.style.display = 'flex';
                    monthBody.style.flexDirection = 'column';
                    monthBody.style.gap = '0.5rem';

                    // Render deleted items first (Red)
                    deleted.forEach(item => {
                        const itemDiv = document.createElement('div');
                        itemDiv.style.display = 'flex';
                        itemDiv.style.alignItems = 'center';
                        itemDiv.style.gap = '0.4rem';
                        itemDiv.style.color = 'var(--danger)';
                        itemDiv.innerHTML = `<span style="font-size:0.75rem; background:rgba(239,68,68,0.15); padding:2px 6px; border-radius:4px; font-weight:600;">삭제</span> <span style="flex: 1;">${item.text}</span> <span style="font-weight:600;">${item.qty}대</span>`;
                        monthBody.appendChild(itemDiv);
                    });

                    // Render added items second (Green)
                    added.forEach(item => {
                        const itemDiv = document.createElement('div');
                        itemDiv.style.display = 'flex';
                        itemDiv.style.alignItems = 'center';
                        itemDiv.style.gap = '0.4rem';
                        itemDiv.style.color = 'var(--success)';
                        itemDiv.innerHTML = `<span style="font-size:0.75rem; background:rgba(16,185,129,0.15); padding:2px 6px; border-radius:4px; font-weight:600;">추가</span> <span style="flex: 1;">${item.text}</span> <span style="font-weight:600;">${item.qty}대</span>`;
                        monthBody.appendChild(itemDiv);
                    });

                    monthSec.appendChild(monthBody);
                    bodyEl.appendChild(monthSec);
                }
            });

            if (!hasAnyChange) {
                const noChangeDiv = document.createElement('div');
                noChangeDiv.style.textAlign = 'center';
                noChangeDiv.style.padding = '2rem';
                noChangeDiv.style.color = 'var(--text-secondary)';
                noChangeDiv.innerHTML = '📋 해당 기종의 세부 품명 변동 내역이 없습니다.<br><span style="font-size: 0.85rem;">(총 수량 및 월별 수량 차이가 없으나 다른 메타데이터 속성이 변경되었을 수 있습니다.)</span>';
                bodyEl.appendChild(noChangeDiv);
            }

            modal.style.display = 'flex';
            document.body.style.overflow = 'hidden';
        }

        function closeCompareDetail() {
            document.getElementById('compare-detail-overlay').style.display = 'none';
            document.body.style.overflow = '';
        }

        function renderTable() {
            const tableContainer = document.getElementById('table-container');
            const summaryContainer = document.getElementById('summary-container');
            const dualContainer = document.getElementById('dual-container');
            
            tableContainer.style.display = 'block';
            summaryContainer.style.display = 'none';
            dualContainer.style.display = 'none';
            
            const tableHead = document.getElementById('table-head');
            const tableBody = document.getElementById('table-body');
            tableHead.innerHTML = ''; tableBody.innerHTML = '';
            if (typeof clearCellSelection === 'function') clearCellSelection();

            const activeHeaders = userVisibleHeaders;
            const labels = headerLabels;

            const headFrag = document.createDocumentFragment();
            activeHeaders.forEach(h => {
                const th = document.createElement('th');
                th.style.cursor = 'pointer';
                th.style.userSelect = 'none';
                
                let labelText = labels[h] || h;
                if (currentSortKey === h) {
                    labelText += currentSortDirection === 'asc' ? ' ▲' : ' ▼';
                    th.style.color = '#3b82f6'; // Highlight sort column
                } else {
                    labelText += ' ↕';
                }
                th.textContent = labelText;
                
                th.onclick = () => {
                    if (currentSortKey === h) {
                        currentSortDirection = currentSortDirection === 'asc' ? 'desc' : 'asc';
                    } else {
                        currentSortKey = h;
                        currentSortDirection = 'asc';
                    }
                    runWithLoading(() => applyFilters(), '데이터 정렬 중...');
                };
                headFrag.appendChild(th);
            });
            tableHead.appendChild(headFrag);

            const limit = Math.min(filteredData.length, 1000);
            const bodyFrag = document.createDocumentFragment();
            for (let i = 0; i < limit; i++) {
                const row = filteredData[i];
                const tr = document.createElement('tr');
                tr.style.cursor = 'pointer';
                tr.addEventListener('dblclick', () => {
                    showItemDetail(row);
                });
                tr.addEventListener('click', () => selectMainRow(row, tr));
                if (row === selectedMainRow) tr.classList.add('row-selected');
                tr._row = row;
                
                // 미매칭 항목은 배경색으로 구분
                if (row.isUnmapped) {
                    tr.style.background = 'rgba(239, 68, 68, 0.05)';
                }

                activeHeaders.forEach(h => {
                    const td = document.createElement('td');
                    let val = row[h] || '-';
                    
                    // 미매칭 데이터의 경우 필드명이 다를 수 있음
                    if (row.isUnmapped) {
                        if (h === 'Model') {
                            val = row['UnmappedModel'] || row['Model'] || '-';
                            td.style.color = 'var(--danger)';
                            td.style.fontWeight = '600';
                        }
                        if (h === 'Product') val = row['ProductName'] || '-';
                        if (h === 'Code') val = row['ModelCode'] || '-';
                    }

                    td.textContent = val;
                    if (h === 'Qty') td.style.fontWeight = 'bold';
                    // 생산월이 바뀐 호기: 월 칸에 '계획월 → SAP월' 표시 (필터·정렬은 계획 월 기준 그대로)
                    if (h === 'Month' && row.SapMonth && row.SapMonth !== row.Month) {
                        td.innerHTML = `${escapeHtmlText(row.Month || '')} <span style="color:#8b5cf6; font-weight:700;">→ ${escapeHtmlText(row.SapMonth)}</span>`;
                        td.title = `MPS 계획은 ${row.Month}, SAP 생산월은 ${row.SapMonth} (계획 등록 후 SAP에서 생산월이 바뀜)`;
                    }

                    // Model 컬럼에 A급 유니트(PS/PZ) 포함 시 원클릭 바로가기 뱃지 표시 (O(1) 캐시 조회)
                    if (h === 'Model' && !row.isUnmapped) {
                        const unitACount = (row.Serial && compUnitACountBySerial[row.Serial]) || 
                                           (row.SalesDoc && compUnitACountBySalesDoc[row.SalesDoc]) || 0;
                        if (unitACount > 0) {
                            const badge = document.createElement('span');
                            badge.className = 'badge';
                            badge.style.cssText = 'margin-left: 6px; cursor: pointer; font-size: 0.72rem; padding: 1px 6px; background: rgba(245, 158, 11, 0.15); color: #f59e0b; border: 1px solid rgba(245, 158, 11, 0.4); font-weight: 600; vertical-align: middle; display: inline-flex; align-items: center; gap: 2px;';
                            badge.title = `⭐ A급 유니트(${unitACount}종) 확인 (클릭 시 전용 조회)`;
                            badge.innerHTML = `⭐ A급 <span style="font-weight:700;">${unitACount}</span>`;
                            badge.onclick = (e) => {
                                e.stopPropagation();
                                showItemDetail(row, 'unita');
                            };
                            td.appendChild(badge);
                        }
                    }

                    tr.appendChild(td);
                });
                bodyFrag.appendChild(tr);
            }
            tableBody.appendChild(bodyFrag);
        }

        // ========== SAP MHTML Detail Join Logic ==========
        let sapData = { '1842': [], '1840': [], 'component_1842': [], 'component_1840': [] };
        let compBySerial = {};
        let compBySalesDoc = {};
        let compMinMonthOrder = {};
        let selectedCompMaterials = [];

        const allCompHeaders = ['Month', 'Model', 'ParentMat', 'DirectParent', 'SalesDoc', 'Serial', 'Component', 'CompDesc', 'Qty', 'WareCtrl', 'Category'];
        const compHeaderLabels = {
            'Month': '생산월',
            'Model': '기종',
            'ParentMat': '완제품 품번 (Material)',
            'DirectParent': '상위 조립품 (Parent Mat.)',
            'SalesDoc': 'Sales Doc',
            'Serial': '시리얼번호',
            'Component': '가공품 품번 (Component)',
            'CompDesc': '가공품명 (Description)',
            'Qty': '소요량 (Qty)',
            'WareCtrl': '창고관리자 (PS/PZ)',
            'Category': '구분'
        };
        let compUserVisibleHeaders = [...allCompHeaders];
        let compSortKey = null;
        let compSortDirection = 'asc';

        function loadCompUserPreferences() {
            try {
                const saved = localStorage.getItem('comp_user_visible_headers');
                if (saved) {
                    const parsed = JSON.parse(saved);
                    if (Array.isArray(parsed) && parsed.length > 0) {
                        compUserVisibleHeaders = parsed.filter(h => allCompHeaders.includes(h));
                        // 신규 열(상위 조립품)은 기존 저장 설정에도 1회 자동 추가 (완제품 품번 바로 뒤)
                        if (!localStorage.getItem('comp_direct_parent_added') && !compUserVisibleHeaders.includes('DirectParent')) {
                            const pi = compUserVisibleHeaders.indexOf('ParentMat');
                            compUserVisibleHeaders.splice(pi === -1 ? compUserVisibleHeaders.length : pi + 1, 0, 'DirectParent');
                            localStorage.setItem('comp_user_visible_headers', JSON.stringify(compUserVisibleHeaders));
                        }
                        localStorage.setItem('comp_direct_parent_added', '1');
                    }
                }
            } catch(e){}
            renderCompColumnSettingsDropdown();
        }

        function saveCompUserPreferences() {
            try {
                localStorage.setItem('comp_user_visible_headers', JSON.stringify(compUserVisibleHeaders));
            } catch(e){}
        }

        function toggleCompColumnSettings(e) {
            if (e) e.stopPropagation();
            const dropdown = document.getElementById('comp-col-settings-dropdown');
            if (dropdown) {
                dropdown.style.display = dropdown.style.display === 'none' ? 'block' : 'none';
            }
        }

        function resetCompColumns() {
            compUserVisibleHeaders = [...allCompHeaders];
            saveCompUserPreferences();
            renderCompColumnSettingsDropdown();
            renderComponentTable();
        }

        function renderCompColumnSettingsDropdown() {
            const container = document.getElementById('comp-col-options-list');
            if (!container) return;
            container.innerHTML = '';
            
            allCompHeaders.forEach(h => {
                const label = document.createElement('label');
                label.style.display = 'flex';
                label.style.alignItems = 'center';
                label.style.gap = '0.5rem';
                label.style.fontSize = '0.85rem';
                label.style.cursor = 'pointer';
                label.style.color = 'var(--text-primary)';
                
                const checkbox = document.createElement('input');
                checkbox.type = 'checkbox';
                checkbox.checked = compUserVisibleHeaders.includes(h);
                checkbox.style.cursor = 'pointer';
                checkbox.onchange = () => {
                    if (checkbox.checked) {
                        if (!compUserVisibleHeaders.includes(h)) {
                            compUserVisibleHeaders.push(h);
                            compUserVisibleHeaders.sort((a, b) => allCompHeaders.indexOf(a) - allCompHeaders.indexOf(b));
                        }
                    } else {
                        if (compUserVisibleHeaders.length <= 1) {
                            alert('최소 1개 이상의 열은 선택되어 있어야 합니다.');
                            checkbox.checked = true;
                            return;
                        }
                        compUserVisibleHeaders = compUserVisibleHeaders.filter(col => col !== h);
                    }
                    saveCompUserPreferences();
                    renderComponentTable();
                };
                
                const span = document.createElement('span');
                span.textContent = compHeaderLabels[h] || h;
                
                label.appendChild(checkbox);
                label.appendChild(span);
                container.appendChild(label);
            });
        }

        // Close component material & column dropdowns when clicking outside
        window.addEventListener('click', function(e) {
            const dropdown = document.getElementById('comp-material-dropdown');
            const btn = document.getElementById('comp-material-btn');
            if (dropdown && btn && !btn.contains(e.target) && !dropdown.contains(e.target)) {
                dropdown.style.display = 'none';
            }

            const colDropdown = document.getElementById('comp-col-settings-dropdown');
            const colBtn = document.querySelector('button[onclick="toggleCompColumnSettings(event)"]');
            if (colDropdown && colDropdown.style.display !== 'none' && (!colBtn || !colBtn.contains(e.target)) && !colDropdown.contains(e.target)) {
                colDropdown.style.display = 'none';
            }
        });

        let compUnitACountBySerial = {};
        let compUnitACountBySalesDoc = {};
        let compSearchBlobBySerial = {};
        let compSearchBlobBySalesDoc = {};
        let isLoadingSapFiles = false;
        const loadedSapMtimes = {};

        function unpackCompactSapRows(format, rows) {
            if (!Array.isArray(rows)) return [];
            if (format === 'compact_comp_v1' || format === 'compact_comp_v2' || format === 'compact_comp_v3') {
                const len = rows.length;
                const out = new Array(len);
                for (let i = 0; i < len; i++) {
                    const r = rows[i];
                    const comp = r[4] || '';
                    const desc = r[5] || '';
                    const parentMat = r[7] || '';
                    const sortStr = r[9] || '';
                    out[i] = {
                        Month: r[0] || '',
                        SalesDoc: r[1] || '',
                        Serial: r[2] || '',
                        Order: r[3] || '',
                        Component: comp,
                        CompDesc: desc,
                        Qty: r[6] || 0,
                        ParentMat: parentMat,
                        ReqDate: r[8] || '',
                        SortString: sortStr,
                        WareCtrl: r[10] || '',
                        WareCtrlDesc: r[11] || '',
                        IsUnitA: !!r[12],
                        Plant: r[13] || '',
                        ProcType: r[14] || '',
                        SpecProc: r[15] || '',
                        IsInhouse: !!r[16],
                        ProdYm: r[17] || 0,
                        DirectParent: r[18] || '',
                        _compLower: comp.toLowerCase(),
                        _descLower: desc.toLowerCase(),
                        _parentLower: (parentMat + ' ' + (r[18] || '')).toLowerCase(),
                        _isSq: !!(sortStr && (sortStr === 'SQ' || sortStr.includes('SQ')))
                    };
                }
                return out;
            }
            if (format === 'compact_plan_v1' || format === 'compact_plan_v2') {
                const len = rows.length;
                const out = new Array(len);
                for (let i = 0; i < len; i++) {
                    const r = rows[i];
                    const modelRaw = r[1] || '';
                    const mat = r[2] || '';
                    const ver = r[8] || '';
                    out[i] = {
                        Month: r[0] || '',
                        ModelRaw: modelRaw,
                        ModelKey: getMatchKey(modelRaw),
                        Material: mat,
                        Customer: r[3] || '',
                        Serial: r[4] || '',
                        Order: r[5] || '',
                        SalesDoc: r[6] || '',
                        StartDate: r[7] || '',
                        Ver: ver,
                        Used: false,
                        _matUpper: mat.trim().toUpperCase(),
                        _verUpper: ver.trim().toUpperCase()
                    };
                }
                return out;
            }
            return [];
        }

        function rebuildComponentIndex() {
            compBySerial = {};
            compBySalesDoc = {};
            compMinMonthOrder = {};
            compUnitACountBySerial = {};
            compUnitACountBySalesDoc = {};
            compSearchBlobBySerial = {};
            compSearchBlobBySalesDoc = {};
            const serialChunks = {};
            const salesDocChunks = {};

            const c1842 = sapData['component_1842'] || [];
            const c1840 = sapData['component_1840'] || [];
            const allLists = [c1842, c1840];

            for (let l = 0; l < allLists.length; l++) {
                const list = allLists[l];
                for (let i = 0, len = list.length; i < len; i++) {
                    const c = list[i];
                    if (c._compLower === undefined) c._compLower = (c.Component || '').toLowerCase();
                    if (c._descLower === undefined) c._descLower = (c.CompDesc || '').toLowerCase();
                    if (c._parentLower === undefined) c._parentLower = (c.ParentMat || '').toLowerCase();
                    if (c._isSq === undefined) c._isSq = !!(c.SortString && (c.SortString === 'SQ' || c.SortString.includes('SQ')));
                    if (c._monthOrder === undefined) c._monthOrder = c.ProdYm || getMonthOrder(c.Month); // 연도 포함(YYYYMM) 우선

                    const token = c._compLower + ' ' + c._descLower;

                    if (c.Serial && c.Serial !== '-') {
                        const s = c.Serial;
                        if (!compBySerial[s]) {
                            compBySerial[s] = [];
                            serialChunks[s] = [];
                        }
                        compBySerial[s].push(c);
                        serialChunks[s].push(token);
                        if (c.IsUnitA) {
                            compUnitACountBySerial[s] = (compUnitACountBySerial[s] || 0) + 1;
                        }
                    }
                    if (c.SalesDoc && c.SalesDoc !== '-') {
                        const sd = c.SalesDoc;
                        if (!compBySalesDoc[sd]) {
                            compBySalesDoc[sd] = [];
                            salesDocChunks[sd] = [];
                        }
                        compBySalesDoc[sd].push(c);
                        salesDocChunks[sd].push(token);
                        if (c.IsUnitA) {
                            compUnitACountBySalesDoc[sd] = (compUnitACountBySalesDoc[sd] || 0) + 1;
                        }
                    }
                    if (c.Component) {
                        const mOrder = c._monthOrder;
                        if (compMinMonthOrder[c.Component] === undefined || mOrder < compMinMonthOrder[c.Component]) {
                            compMinMonthOrder[c.Component] = mOrder;
                        }
                    }
                }
            }

            // Precompute _isNoHistory and search blobs once
            // 시스템 생산 이력X: 서버의 "부품 생산 이력 대장"(과거 SAP 이력 누적, 품번 → 최초 생산년월)에
            // 이 행의 생산월보다 이른 기록이 없을 때만 해당. 대장이 없으면 현재 조회 데이터 기준으로 판정.
            const histMap = componentFirstYmMap;
            for (let l = 0; l < allLists.length; l++) {
                const list = allLists[l];
                for (let i = 0, len = list.length; i < len; i++) {
                    const c = list[i];
                    const firstYm = histMap && c.ProdYm ? histMap[(c.Component || '').trim().toUpperCase()] : undefined;
                    if (firstYm !== undefined) {
                        c._isNoHistory = firstYm >= c.ProdYm;
                    } else {
                        const minOrder = compMinMonthOrder[c.Component];
                        c._isNoHistory = (minOrder !== undefined && c._monthOrder === minOrder);
                    }
                }
            }

            for (const s in serialChunks) {
                compSearchBlobBySerial[s] = serialChunks[s].join('\n');
            }
            for (const sd in salesDocChunks) {
                compSearchBlobBySalesDoc[sd] = salesDocChunks[sd].join('\n');
            }
        }

        // 부품 생산 이력 대장 (품번 → 최초 생산년월 YYYYMM). 서버가 SAP 동기화마다 누적 갱신
        let componentFirstYmMap = null;
        let componentHistoryInfo = null;
        async function loadComponentHistory() {
            try {
                const res = await fetch('/api/component-history');
                if (!res.ok) return false;
                const data = await res.json();
                if (!data || !data.firstYm) return false;
                const changed = !componentHistoryInfo || !data.info || componentHistoryInfo.updatedAt !== data.info.updatedAt;
                componentFirstYmMap = data.firstYm;
                componentHistoryInfo = data.info || null;
                const lbl = document.getElementById('comp-no-history-label');
                if (lbl && componentHistoryInfo && componentHistoryInfo.earliestYm) {
                    const y = String(componentHistoryInfo.earliestYm);
                    lbl.title = `부품 생산 이력 대장 기준: ${y.slice(2, 4)}.${y.slice(4, 6)}월 이후 SAP 소요 기록 ${componentHistoryInfo.components.toLocaleString()}개 품번 중, 해당 생산월 이전 소요 기록이 없는 부품만 표시합니다. (SAP 동기화 때마다 이력이 누적됩니다)`;
                }
                return changed;
            } catch (e) {
                console.warn('[ComponentHistory] load failed:', e);
                return false;
            }
        }

        async function loadSavedSapFiles() {
            loadCvNotes();
            if (isLoadingSapFiles) return;
            isLoadingSapFiles = true;
            loadCompUserPreferences();
            try {
                const types = ['1842', '1840', 'component_1842', 'component_1840'];
                let anyChanged = false;
                let latestMtime = null;

                if (await loadComponentHistory()) anyChanged = true;

                await Promise.all(types.map(async (type) => {
                    const knownMtime = loadedSapMtimes[type] || 0;
                    const res = await fetch(`/api/load-sap/${type}?mtimeMs=${knownMtime}`);
                    if (!res.ok) return;
                    const data = await res.json();
                    if (!data.exists) return;

                    if (data.mtime) {
                        const d = new Date(data.mtime);
                        if (!latestMtime || d > latestMtime) latestMtime = d;
                    }

                    const btn = document.getElementById(`btn-${type}`);
                    if (btn) {
                        let label = type;
                        if (type === 'component_1842') label = '가공품(1842)';
                        else if (type === 'component_1840') label = '가공품(1840)';
                        btn.textContent = `✅ 서버 저장됨 (${label})`;
                        btn.style.background = 'var(--success)';
                        btn.style.color = 'white';
                    }
                    const cancelBtn = document.getElementById(`btn-cancel-${type}`);
                    if (cancelBtn) {
                        cancelBtn.style.display = 'inline-block';
                    }

                    if (data.notModified && sapData[type] && sapData[type].length > 0) {
                        return;
                    }

                    if (data.format && Array.isArray(data.rows)) {
                        sapData[type] = unpackCompactSapRows(data.format, data.rows);
                        if (data.mtimeMs) loadedSapMtimes[type] = data.mtimeMs;
                        anyChanged = true;
                    } else if (data.content) {
                        sapData[type] = parseSapMhtml(data.content, false, type);
                        if (data.mtimeMs) loadedSapMtimes[type] = data.mtimeMs;
                        anyChanged = true;
                    }
                }));

                if (latestMtime) {
                    const timeStr = `${latestMtime.getMonth()+1}월 ${latestMtime.getDate()}일 ${String(latestMtime.getHours()).padStart(2,'0')}:${String(latestMtime.getMinutes()).padStart(2,'0')}`;
                    const timeEl = document.getElementById('sap-last-sync-time');
                    if (timeEl) timeEl.textContent = `(최근 동기화: ${timeStr})`;
                }

                if (anyChanged) {
                    rebuildComponentIndex();
                    checkJoinReady();

                    // 만약 이미 화면에 분석된 MPS 데이터가 있다면, 새로 수집된 최신 SAP 데이터로 즉시 자동 결합 및 화면 갱신
                    if (originalRawData && originalRawData.length > 0) {
                        console.log('[SAP Sync] Automatically updating active table with latest SAP details...');
                        joinSapDetails(true);
                        checkJoinReady();
                    }
                }
            } catch (err) {
                console.error('Failed to load saved SAP files from server:', err);
            } finally {
                isLoadingSapFiles = false;
            }
        }

        async function triggerOneStopSapSync() {
            return triggerSapSync();
        }

        async function uploadSapToServer(file, type) {
            try {
                const formData = new FormData();
                formData.append('file', file);
                formData.append('type', type);
                const res = await fetch('/api/upload-sap', {
                    method: 'POST',
                    headers: getAdminHeaders(),
                    body: formData
                });
                if (!res.ok) {
                    console.error('Failed to save SAP file on server');
                } else {
                    console.log('Successfully saved SAP file on server');
                }
            } catch (err) {
                console.error('Error uploading SAP file to server:', err);
            }
        }

        async function cancelSapFile(type) {
            sapData[type] = [];
            delete loadedSapMtimes[type];
            if (type && type.startsWith('component')) {
                rebuildComponentIndex();
                rebuildComponentMaterialDropdown();
                renderComponentTable();
            }
            document.getElementById(`sap-${type}`).value = '';
            const btn = document.getElementById(`btn-${type}`);
            if (btn) {
                btn.textContent = '파일 선택';
                btn.style.background = 'var(--surface-hover)';
                btn.style.color = 'var(--text-primary)';
            }
            const cancelBtn = document.getElementById(`btn-cancel-${type}`);
            if (cancelBtn) {
                cancelBtn.style.display = 'none';
            }
            
            try {
                await fetch('/api/clear-sap', {
                    method: 'POST',
                    headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                    body: JSON.stringify({ type })
                });
            } catch (err) {
                console.error('Error clearing SAP file from server:', err);
            }
            checkJoinReady();
        }

        function handleSapFile(input, type) {
            const file = input.files[0];
            if (!file) return;
            
            const reader = new FileReader();
            reader.onload = async function(e) {
                const content = e.target.result;
                const parsed = parseSapMhtml(content, true, type);
                sapData[type] = parsed;
                if (type && type.startsWith('component')) {
                    rebuildComponentIndex();
                    rebuildComponentMaterialDropdown();
                    renderComponentTable();
                }
                document.getElementById(`btn-${type}`).textContent = `✅ ${file.name.substring(0, 10)}...`;
                document.getElementById(`btn-${type}`).style.background = 'var(--success)';
                document.getElementById(`btn-${type}`).style.color = 'white';
                
                const cancelBtn = document.getElementById(`btn-cancel-${type}`);
                if (cancelBtn) {
                    cancelBtn.style.display = 'inline-block';
                }

                await uploadSapToServer(file, type);
                checkJoinReady();
            };
            reader.readAsText(file);
        }

        let isSapJoinCollapsed = true;

        function toggleSapJoinSection(forceOpen = null) {
            const body = document.getElementById('sap-join-body');
            const icon = document.getElementById('sap-join-toggle-icon');
            const text = document.getElementById('sap-join-toggle-text');
            if (!body) return;

            if (forceOpen !== null) {
                isSapJoinCollapsed = !forceOpen;
            } else {
                isSapJoinCollapsed = !isSapJoinCollapsed;
            }

            if (isSapJoinCollapsed) {
                body.style.display = 'none';
                if (icon) icon.textContent = '▼';
                if (text) text.textContent = '수동 관리 펼치기';
            } else {
                body.style.display = 'flex';
                if (icon) icon.textContent = '▲';
                if (text) text.textContent = '수동 관리 접기';
            }
        }

        function checkJoinReady() {
            const hasData = (sapData['1842'] && sapData['1842'].length > 0) || (sapData['1840'] && sapData['1840'].length > 0);
            const btn = document.getElementById('join-btn');
            const isAlreadyJoined = Array.isArray(rawData) && rawData.some(r => r.Serial || r.SalesDoc);

            if (btn) {
                btn.disabled = !hasData;
                btn.style.opacity = hasData ? '1' : '0.5';
                btn.style.cursor = hasData ? 'pointer' : 'not-allowed';

                if (isAlreadyJoined) {
                    btn.innerHTML = '<span>✅</span> <span>자동 결합 완료 (재실행 가능)</span>';
                    btn.style.background = 'linear-gradient(135deg, #059669, #10b981)';
                    btn.style.boxShadow = '0 2px 8px rgba(16,185,129,0.3)';
                } else {
                    btn.innerHTML = '<span>🔗</span> <span>결합 실행</span>';
                    btn.style.background = 'var(--accent-color)';
                    btn.style.boxShadow = 'none';
                }
            }

            const autoBadge = document.getElementById('sap-join-auto-badge');
            if (autoBadge) {
                if (isAlreadyJoined) {
                    autoBadge.style.display = 'inline-block';
                    autoBadge.textContent = '✅ 자동 결합 적용됨';
                    autoBadge.style.background = 'rgba(16, 185, 129, 0.15)';
                    autoBadge.style.color = '#34d399';
                } else if (hasData) {
                    autoBadge.style.display = 'inline-block';
                    autoBadge.textContent = '⚡ SAP 데이터 준비됨';
                    autoBadge.style.background = 'rgba(59, 130, 246, 0.15)';
                    autoBadge.style.color = '#60a5fa';
                } else {
                    autoBadge.style.display = 'none';
                }
            }

            const hasComponent = (sapData['component_1842'] && sapData['component_1842'].length > 0) || (sapData['component_1840'] && sapData['component_1840'].length > 0);
            const tabComp = document.getElementById('tab-component');
            if (tabComp) {
                tabComp.style.display = hasComponent ? 'inline-block' : 'none';
            }
        }

        function decodeQuotedPrintable(str) {
            if (!str) return '';
            return str
                .replace(/=\r?\n/g, '')
                .replace(/=([0-9A-F]{2})/gi, (match, hex) => String.fromCharCode(parseInt(hex, 16)));
        }

        function parseSapMhtml(mhtml, showAlert = true, type = null) {
            // Decode Quoted-Printable format first
            const decoded = decodeQuotedPrintable(mhtml || '');
            
            // 1. HTML 부분만 정교하게 추출 (태그 기준)
            let html = decoded;
            const lowerMhtml = decoded.toLowerCase();
            const htmlStart = lowerMhtml.indexOf('<html');
            const htmlEnd = lowerMhtml.lastIndexOf('</html>');
            
            if (htmlStart !== -1 && htmlEnd !== -1) {
                html = decoded.substring(htmlStart, htmlEnd + 7);
            }

            const parser = new DOMParser();
            const doc = parser.parseFromString(html, 'text/html');
            
            // Find target table
            const allTables = doc.querySelectorAll('table');
            let targetTable = null;
            if (allTables.length > 0) {
                let maxRows = 0;
                allTables.forEach(t => {
                    if (t.rows.length > maxRows) {
                        maxRows = t.rows.length;
                        targetTable = t;
                    }
                });
            }
            
            if (!targetTable) return [];
            
            if (type && type.startsWith('component')) {
                return extractComponentFromTable(targetTable, showAlert);
            } else {
                return extractFromTable(targetTable, showAlert);
            }
        }

        function extractComponentFromTable(table, showAlert = true) {
            const rows = Array.from(table.querySelectorAll('tr'));
            if (rows.length < 2) return [];

            // Find header
            let headerRow = rows[0];
            let headerCells = Array.from(headerRow.querySelectorAll('td, th')).map(c => c.textContent.trim().toUpperCase());
            
            if (!headerCells.some(c => c.includes('COMPONENT') || c.includes('COMP.DESC.'))) {
                for(let i=1; i<Math.min(10, rows.length); i++) {
                    const cells = Array.from(rows[i].querySelectorAll('td, th')).map(c => c.textContent.trim().toUpperCase());
                    if (cells.some(c => c.includes('COMPONENT') || c.includes('COMP.DESC.'))) {
                        headerRow = rows[i];
                        headerCells = cells;
                        break;
                    }
                }
            }

            const findIdx = (keywords) => {
                let idx = headerCells.findIndex(cell => keywords.some(k => cell === k));
                if (idx !== -1) return idx;
                return headerCells.findIndex(cell => keywords.some(k => cell.includes(k)));
            };

            const mapping = {
                mon: findIdx(['PROD.MONTH', 'PROD.MON', '생산월', 'MONTH']),
                salesDoc: findIdx(['S/O ORDER', 'SALES DOC', '판매문서', 'SALESDOC']),
                serial: findIdx(['SERIAL NO', 'SERIALNO', '시리얼']),
                order: findIdx(['ORDER', '오더']),
                component: findIdx(['COMPONENT', '하위자재', '부품']),
                compDesc: findIdx(['COMP.DESC.', 'COMP.DESC', '자재명', '부품명']),
                qty: findIdx(['REQUIREMENT QUANTITY', 'REQUIREMENT QTY', '소요량', '소요']),
                // 완제품 = 'Material Number'(오더 자재), 'Parent Mat.' = 바로 위 조립품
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

            const data = [];
            const startIndex = rows.indexOf(headerRow) + 1;
            
            for (let i = startIndex; i < rows.length; i++) {
                const cells = Array.from(rows[i].querySelectorAll('td')).map(c => c.textContent.trim());
                if (cells.length < 5) continue;

                // 삭제 품목 (Deleted Item = X) 자동 제외
                const isDeleted = mapping.deletedItem !== -1 && (cells[mapping.deletedItem] || '').trim().toUpperCase() === 'X';
                if (isDeleted) continue;

                const monVal = cells[mapping.mon] || ''; 
                let mNum = null;
                const dateDigits = monVal.replace(/[^0-9]/g, '');
                if (dateDigits.length >= 6) mNum = parseInt(dateDigits.substring(4, 6));
                else if (dateDigits.length >= 1) mNum = parseInt(dateDigits);

                if (!mNum || mNum > 12) continue;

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
                // 사내 가공품(E) 판정: ProcType이 'E'이거나, 성주공장(1842) 외주가공(44) 품목이면서 A급 유니트가 아닌 경우
                const isInhouse = procType ? (procType === 'E' || (plant === '1842' && !isUnitA)) : (!isUnitA);

                data.push({
                    Month: mNum + '월',
                    SalesDoc: cells[mapping.salesDoc] || '',
                    Serial: cells[mapping.serial] || '',
                    Order: cells[mapping.order] || '',
                    Component: cells[mapping.component] || '',
                    CompDesc: cells[mapping.compDesc] || '',
                    Qty: parseFloat(cells[mapping.qty]) || 0,
                    ParentMat: cells[mapping.parentMat] || '',
                    DirectParent: mapping.directParent !== -1 ? (cells[mapping.directParent] || '') : '',
                    ReqDate: cells[mapping.reqDate] || '',
                    SortString: sortStr,
                    WareCtrl: wCtrl,
                    WareCtrlDesc: wDesc,
                    IsUnitA: isUnitA,
                    Plant: plant,
                    ProcType: procType,
                    SpecProc: specProc,
                    IsInhouse: isInhouse
                });
            }
            
            if (data.length > 0) {
                if (showAlert) alert(`✅ SAP 가공품 소요 데이터 파싱 성공: 총 ${data.length}건의 데이터를 읽어왔습니다. (삭제 품목 자동 제외)`);
            } else {
                if (showAlert) alert(`⚠️ 데이터를 찾지 못했습니다. 컬럼 헤더(Component, S/O Order 등)가 포함되어 있는지 확인해주세요.`);
            }
            return data;
        }

        function extractFromTable(table, showAlert = true) {
            const rows = Array.from(table.querySelectorAll('tr'));
            if (rows.length < 2) return [];

            // 헤더 찾기 (첫 번째 행 또는 <td>가 많은 행)
            let headerRow = rows[0];
            let headerCells = Array.from(headerRow.querySelectorAll('td, th')).map(c => c.textContent.trim().toUpperCase());
            
            // 만약 첫 행이 헤더가 아니라면 검색
            if (!headerCells.some(c => c.includes('MATERIAL') || c.includes('PROD'))) {
                for(let i=1; i<Math.min(5, rows.length); i++) {
                    const cells = Array.from(rows[i].querySelectorAll('td, th')).map(c => c.textContent.trim().toUpperCase());
                    if (cells.some(c => c.includes('MATERIAL') || c.includes('PROD'))) {
                        headerRow = rows[i];
                        headerCells = cells;
                        break;
                    }
                }
            }

            const findIdx = (keywords) => {
                let idx = headerCells.findIndex(cell => keywords.some(k => cell === k));
                if (idx !== -1) return idx;
                return headerCells.findIndex(cell => keywords.some(k => {
                    if (k === 'MATERIAL' && cell.includes('DESCRIPTION')) return false;
                    return cell.includes(k);
                }));
            };

            const mapping = {
                mon: findIdx(['PROD.MON', 'MONTH', '생산월']),
                model: findIdx(['MATERIAL DESCRIPTION', 'MODEL', '기종']),
                material: findIdx(['MATERIAL', '품명', '자재코드']), // Material 코드 전용 매핑
                customer: findIdx(['CUSTOMER NAME', 'CUSTOMER', '고객']),
                serial: findIdx(['SERIAL NO', 'S/O SERIAL', '시리얼']),
                order: findIdx(['ORDER', '오더', '주문']),
                salesDoc: findIdx(['SALES DOC', 'SALESDOC', '판매문서']),
                startDate: findIdx(['START DATE', '시작일', 'STARTDATE']),
                ver: findIdx(['VER.', 'VERSION', '버전']),
                deletedItem: findIdx(['DELETED ITEM', 'DELETED', 'DELETE ITEM', '삭제'])
            };

            const data = [];
            const startIndex = rows.indexOf(headerRow) + 1;
            
            for (let i = startIndex; i < rows.length; i++) {
                const cells = Array.from(rows[i].querySelectorAll('td')).map(c => c.textContent.trim());
                if (cells.length < 5) continue;

                // 삭제 품목 (Deleted Item = X) 자동 제외
                const isDeleted = mapping.deletedItem !== -1 && (cells[mapping.deletedItem] || '').trim().toUpperCase() === 'X';
                if (isDeleted) continue;

                const monVal = cells[mapping.mon] || ''; 
                let mNum = null;
                
                // 날짜 추출 개선: 202608, 2026.08, 08 등 대응
                const dateDigits = monVal.replace(/[^0-9]/g, '');
                if (dateDigits.length >= 6) mNum = parseInt(dateDigits.substring(4, 6));
                else if (dateDigits.length >= 1) mNum = parseInt(dateDigits);

                if (!mNum || mNum > 12) continue;
                
                data.push({
                    Month: mNum + '월',
                    ModelRaw: cells[mapping.model],
                    ModelKey: getMatchKey(cells[mapping.model]),
                    Material: cells[mapping.material] || '', // Material 코드 저장
                    Customer: cells[mapping.customer],
                    Serial: cells[mapping.serial],
                    Order: cells[mapping.order],
                    SalesDoc: cells[mapping.salesDoc],
                    StartDate: cells[mapping.startDate],
                    Ver: cells[mapping.ver] || '',
                    Used: false
                });
            }
            
            if (data.length > 0) {
                if (showAlert) alert(`✅ SAP 데이터 파싱 성공: 총 ${data.length}건의 데이터를 읽어왔습니다.`);
            } else {
                if (showAlert) alert(`⚠️ 데이터를 찾지 못했습니다. 컬럼 헤더(Prod.Mon, Material Description 등)가 포함되어 있는지 확인해주세요.`);
            }
            return data;
        }


        function performSapJoin(rawList, unusedList, sapDataForJoin) {
            if (!manualSiteMap || Object.keys(manualSiteMap).length === 0) {
                parseSiteMaster();
            }

            const preparePlantList = (list) => {
                const cloned = (list || []).map(s => {
                    const custLower = (s.Customer || '').toLowerCase();
                    const isDummy = custLower.includes('dummy') || custLower.includes('pre-order') || custLower.includes('preorder');
                    return {
                        ...s,
                        Used: false,
                        _isDummy: isDummy,
                        _matUpper: s._matUpper !== undefined ? s._matUpper : (s.Material || '').trim().toUpperCase(),
                        _verUpper: s._verUpper !== undefined ? s._verUpper : (s.Ver || '').trim().toUpperCase()
                    };
                });
                // Pre-sort once: real customers before dummy/pre-order
                cloned.sort((a, b) => (a._isDummy === b._isDummy ? 0 : (a._isDummy ? 1 : -1)));
                // Index by Month for O(1) bucket lookup
                const byMonth = {};
                for (let i = 0, len = cloned.length; i < len; i++) {
                    const item = cloned[i];
                    const m = item.Month || '';
                    if (!byMonth[m]) byMonth[m] = [];
                    byMonth[m].push(item);
                }
                return { all: cloned, byMonth };
            };

            const sapPrepared = {
                '1842': preparePlantList(sapDataForJoin['1842']),
                '1840': preparePlantList(sapDataForJoin['1840'])
            };
            const sapDataCopy = {
                '1842': sapPrepared['1842'].all,
                '1840': sapPrepared['1840'].all
            };

            const isSuffixCompatible = (mpsProd, sapMat) => {
                if (!mpsProd || !sapMat) return false;
                const mpsParts = mpsProd.toString().trim().split('-');
                const sapParts = sapMat.toString().trim().split('-');
                if (mpsParts.length > 1 && sapParts.length > 1) {
                    for (let i = 0; i < mpsParts.length - 1; i++) {
                        if (mpsParts[i].toUpperCase() !== sapParts[i].toUpperCase()) return false;
                    }
                    const mpsLast = mpsParts[mpsParts.length - 1].toUpperCase();
                    const sapLast = sapParts[sapParts.length - 1].toUpperCase();
                    
                    const mpsLetterMatch = mpsLast.match(/[A-Z]+/g);
                    const sapLetterMatch = sapLast.match(/[A-Z]+/g);
                    
                    const mpsLetter = mpsLetterMatch ? mpsLetterMatch[0] : '';
                    const sapLetter = sapLetterMatch ? sapLetterMatch[0] : '';
                    
                    const mpsDigits = mpsLast.replace(/[A-Z]/g, '');
                    const sapDigits = sapLast.replace(/[A-Z]/g, '');
                    
                    if (mpsDigits !== sapDigits) return false;
                    if (mpsLetter && sapLetter) {
                        return mpsLetter === sapLetter;
                    }
                    return true;
                }
                return mpsProd.toString().trim().toUpperCase() === sapMat.toString().trim().toUpperCase();
            };

            // We will first expand all rows in rawList and unusedList into 1-qty items
            const expandedRaw = [];
            rawList.forEach(row => {
                const qty = parseInt(row.Qty) || 0;
                for (let i = 0; i < qty; i++) {
                    expandedRaw.push({
                        originalRow: row,
                        matchedSap: null
                    });
                }
            });

            const expandedUnused = [];
            unusedList.forEach(row => {
                const qty = parseInt(row.Qty) || 0;
                for (let i = 0; i < qty; i++) {
                    expandedUnused.push({
                        originalRow: row,
                        matchedSap: null
                    });
                }
            });

            const getSapCandidates = (row, monthOverride) => {
                const isSeongju = row.Site === '성주' || (row.Site && row.Site.includes('성주')) || row.Site === '1842' || row.Site === 1842;
                const plantBucket = isSeongju ? sapPrepared['1842'].byMonth : sapPrepared['1840'].byMonth;
                const monthList = plantBucket[monthOverride !== undefined ? monthOverride : (row.Month || '')] || [];
                if (monthList.length === 0) return monthList;

                const rowCodeUpper = (row.Code || row.ModelCode || '').toString().trim().toUpperCase();
                const isPlCode = rowCodeUpper.startsWith('I');
                if (isSeongju || isPlCode || !rowCodeUpper) return monthList;

                const out = [];
                for (let i = 0, len = monthList.length; i < len; i++) {
                    const s = monthList[i];
                    if (!s._verUpper || s._verUpper === rowCodeUpper) {
                        out.push(s);
                    }
                }
                return out;
            };

            // --- PASS 1: Exact matches for Matched Data ---
            expandedRaw.forEach(item => {
                const row = item.originalRow;
                const mpsProduct = (row.Product || '').trim();
                if (!mpsProduct) return;
                const mpsProductUpper = mpsProduct.toUpperCase();
                const mpsModelKey = getMatchKey(row.Model);
                const rowModel = row.Model;

                const candidates = getSapCandidates(row);
                for (let i = 0, len = candidates.length; i < len; i++) {
                    const s = candidates[i];
                    if (s.Used || !s._matUpper) continue;
                    if (s._matUpper !== mpsProductUpper) continue;
                    if (s.ModelKey === mpsModelKey || (s.ModelRaw && s.ModelRaw.includes(rowModel))) {
                        s.Used = true;
                        item.matchedSap = s;
                        item.sapMatchMethod = 'exact';
                        break;
                    }
                }
            });

            // --- PASS 1: Exact matches for Unused (Unmapped) Data ---
            expandedUnused.forEach(item => {
                const row = item.originalRow;
                const mpsProduct = (row.ProductName || '').trim();
                if (!mpsProduct) return;
                const mpsProductUpper = mpsProduct.toUpperCase();
                const mpsModelKey = getMatchKey(row.UnmappedModel);
                const rowUnmappedModel = row.UnmappedModel;

                const candidates = getSapCandidates(row);
                for (let i = 0, len = candidates.length; i < len; i++) {
                    const s = candidates[i];
                    if (s.Used || !s._matUpper) continue;
                    if (s._matUpper !== mpsProductUpper) continue;
                    if (s.ModelKey === mpsModelKey || (s.ModelRaw && (s.ModelRaw.includes(rowUnmappedModel) || rowUnmappedModel.includes(s.ModelRaw)))) {
                        s.Used = true;
                        item.matchedSap = s;
                        item.sapMatchMethod = 'exact';
                        break;
                    }
                }
            });

            // --- PASS 1.5: 같은 기종(품번 앞부분 정확히 일치) 또는 품번 호환 우선 결합 ---
            // 매칭키(getMatchKey)는 P1000B / P1000MA 처럼 끝 문자를 지워 같은 키가 되므로,
            // 키만으로 추정결합하면 P1000B 계획에 P1000MA 오더가 붙는 문제가 있었다.
            // 전체 행에 대해 기종이 정확히 같은 SAP 오더를 먼저 소진한 뒤, 남은 것만 키 기반 추정결합으로 넘긴다.
            const sapModelBase = (s) => ((s.Material || '').split('-')[0] || (s.ModelRaw || '').split('/')[0] || '').trim().toUpperCase();
            const strictPass = (list, prodField, modelField) => {
                list.forEach(item => {
                    if (item.matchedSap) return;
                    const row = item.originalRow;
                    const mpsProduct = (row[prodField] || '').trim();
                    const mpsModelUpper = (row[modelField] || '').toString().trim().toUpperCase();
                    const mpsProdBase = (mpsProduct.split('-')[0] || '').toUpperCase();
                    const candidates = getSapCandidates(row);
                    for (let i = 0, len = candidates.length; i < len; i++) {
                        const s = candidates[i];
                        if (s.Used) continue;
                        const isMaterialMatch = isSuffixCompatible(mpsProduct, s.Material);
                        const base = sapModelBase(s);
                        const isSameModel = !!base && (base === mpsModelUpper || base === mpsProdBase);
                        if (isMaterialMatch || isSameModel) {
                            s.Used = true;
                            item.matchedSap = s;
                            item.sapMatchMethod = isMaterialMatch ? 'suffix' : 'estimate';
                            break;
                        }
                    }
                });
            };
            strictPass(expandedRaw, 'Product', 'Model');
            strictPass(expandedUnused, 'ProductName', 'UnmappedModel');

            // --- PASS 2: Suffix-compatible matches for remaining unmatched Matched Data ---
            expandedRaw.forEach(item => {
                if (item.matchedSap) return; // Already matched in Pass 1

                const row = item.originalRow;
                const mpsProduct = (row.Product || '').trim();
                const mpsModelKey = getMatchKey(row.Model);
                const rowModel = row.Model;

                const candidates = getSapCandidates(row);
                for (let i = 0, len = candidates.length; i < len; i++) {
                    const s = candidates[i];
                    if (s.Used) continue;
                    const isMaterialMatch = isSuffixCompatible(mpsProduct, s.Material);
                    const isModelMatch = s.ModelKey === mpsModelKey || (s.ModelRaw && s.ModelRaw.includes(rowModel));
                    if (isMaterialMatch || isModelMatch) {
                        s.Used = true;
                        item.matchedSap = s;
                        item.sapMatchMethod = isMaterialMatch ? 'suffix' : 'estimate';
                        break;
                    }
                }
            });

            // --- PASS 2: Suffix-compatible matches for remaining unmatched Unused Data ---
            expandedUnused.forEach(item => {
                if (item.matchedSap) return; // Already matched in Pass 1

                const row = item.originalRow;
                const mpsProduct = (row.ProductName || '').trim();
                const mpsModelKey = getMatchKey(row.UnmappedModel);
                const rowUnmappedModel = row.UnmappedModel;

                const candidates = getSapCandidates(row);
                for (let i = 0, len = candidates.length; i < len; i++) {
                    const s = candidates[i];
                    if (s.Used) continue;
                    const isMaterialMatch = isSuffixCompatible(mpsProduct, s.Material);
                    const isModelMatch = s.ModelKey === mpsModelKey || (s.ModelRaw && (s.ModelRaw.includes(rowUnmappedModel) || rowUnmappedModel.includes(s.ModelRaw)));
                    if (isMaterialMatch || isModelMatch) {
                        s.Used = true;
                        item.matchedSap = s;
                        item.sapMatchMethod = isMaterialMatch ? 'suffix' : 'estimate';
                        break;
                    }
                }
            });

            // --- PASS 3: 월이 바뀐 호기 결합 ---
            // MPS 등록 뒤 SAP에서 생산월이 당겨지거나 밀린 호기(예: 계획 1월 → SAP 12월)는 같은 월끼리 맞추는
            // 위 단계에서 짝을 못 찾아 계획 줄은 미매칭, SAP 호기는 아무 데도 안 보이게 된다.
            // 같은 월 결합을 모두 끝낸 뒤, 남은 계획 줄에 앞뒤 2개월 안의 남은 SAP 호기를 품번이 완전히 같을 때만 붙인다 (가까운 달 우선).
            const monthNumOf = (m) => { const n = parseInt(String(m || '').replace(/[^0-9]/g, ''), 10); return n >= 1 && n <= 12 ? n : null; };
            const monthLabel = (n) => `${n}월`;
            const monthShiftPass = (list, prodField) => {
                list.forEach(item => {
                    if (item.matchedSap) return;
                    const row = item.originalRow;
                    const mpsProductUpper = (row[prodField] || '').trim().toUpperCase();
                    const base = monthNumOf(row.Month);
                    if (!mpsProductUpper || !base) return;
                    for (const delta of [-1, 1, -2, 2]) {
                        const n = ((base - 1 + delta + 12) % 12) + 1;
                        const candidates = getSapCandidates(row, monthLabel(n));
                        const s = candidates.find(c => !c.Used && c._matUpper && c._matUpper === mpsProductUpper);
                        if (s) {
                            s.Used = true;
                            item.matchedSap = s;
                            item.sapMatchMethod = 'monthShift';
                            item.sapMonth = s.Month || monthLabel(n);
                            return;
                        }
                    }
                });
            };
            monthShiftPass(expandedRaw, 'Product');
            monthShiftPass(expandedUnused, 'ProductName');

            // 추정결합된 행은 MPS 계획 품번이 아니라 실제 SAP 오더의 품번/기종을 표시 (MPS 원래 값은 MpsProduct/MpsModel에 보관)
            // 예) MPS 1월 P1000B 계획에 SAP 오더(ML0322-000030)가 P1000MA-F0TP-0-E30으로 잡혀 있으면 P1000MA로 보여준다.
            const applySapActualIdentity = (newRow, prodField, modelField, sapMatch, isExact) => {
                const sapMat = (sapMatch.Material || '').trim();
                if (isExact || !sapMat) return;
                const curProd = (newRow[prodField] || '').replace(/\s*\(🔗[^)]*\)/g, '').trim();
                if (curProd.toUpperCase() === sapMat.toUpperCase()) return;
                newRow.MpsProduct = curProd;
                newRow[prodField] = sapMat + ' (🔗추정결합)';
                const sapBase = (sapMat.split('-')[0] || '').trim();
                const curModel = (newRow[modelField] || '').toString().trim();
                if (sapBase && curModel && sapBase.toUpperCase() !== curModel.toUpperCase()) {
                    newRow.MpsModel = curModel;
                    newRow[modelField] = sapBase;
                }
            };

            // Now reconstruct newRawData and newUnusedData
            const newRawData = [];
            expandedRaw.forEach(item => {
                const row = item.originalRow;
                const sapMatch = item.matchedSap;
                const newRow = { ...row, Qty: 1 };
                
                if (sapMatch) {
                    newRow.Customer = sapMatch.Customer;
                    newRow.Serial = sapMatch.Serial;
                    newRow.OrderNum = sapMatch.Order;
                    newRow.SalesDoc = sapMatch.SalesDoc;
                    newRow.StartDate = sapMatch.StartDate;
                    newRow.SapMatchMethod = item.sapMatchMethod;
                    newRow.SapMaterial = sapMatch.Material || '';
                    newRow.SapModel = sapMatch.ModelRaw || '';
                    newRow.Ver = sapMatch.Ver || newRow.Ver || '';
                    newRow.LineCode = sapMatch.Ver || newRow.LineCode || '';
                    
                    const prodStr = newRow.Product || '';
                    const isExact = (item.sapMatchMethod === 'exact' || item.sapMatchMethod === 'suffix' || item.sapMatchMethod === 'monthShift');
                    const badgeText = isExact ? '(🔗확정결합)' : '(🔗추정결합)';
                    if (item.sapMatchMethod === 'monthShift') { newRow.SapMonth = item.sapMonth; newRow.MonthShift = `${row.Month} → ${item.sapMonth}`; }
                    if (!prodStr.includes('(🔗확정결합)') && !prodStr.includes('(🔗추정결합)') && !prodStr.includes('(🔗결합)')) {
                        newRow.Product = prodStr + ' ' + badgeText;
                    }
                    applySapActualIdentity(newRow, 'Product', 'Model', sapMatch, isExact);
                    
                    if (sapMatch.Ver) {
                        let foundSite = null;
                        const cleanVer = (sapMatch.Ver || '').trim().toUpperCase();
                        for (const [verPrefix, siteName] of Object.entries(manualSiteMap)) {
                            const cleanPrefix = verPrefix.trim().toUpperCase();
                            if (cleanPrefix && cleanVer.startsWith(cleanPrefix)) {
                                foundSite = siteName;
                                break;
                            }
                        }
                        if (foundSite) {
                            newRow.LineName = foundSite;
                        }
                    }
                }
                newRawData.push(newRow);
            });

            const newUnusedData = [];
            expandedUnused.forEach(item => {
                const row = item.originalRow;
                const sapMatch = item.matchedSap;
                const newRow = { ...row, Qty: 1 };
                
                if (sapMatch) {
                    newRow.Customer = sapMatch.Customer;
                    newRow.Serial = sapMatch.Serial;
                    newRow.OrderNum = sapMatch.Order;
                    newRow.SalesDoc = sapMatch.SalesDoc;
                    newRow.StartDate = sapMatch.StartDate;
                    newRow.SapMatchMethod = item.sapMatchMethod;
                    newRow.SapMaterial = sapMatch.Material || '';
                    newRow.SapModel = sapMatch.ModelRaw || '';
                    newRow.Ver = sapMatch.Ver || newRow.Ver || '';
                    newRow.LineCode = sapMatch.Ver || newRow.LineCode || '';
                    
                    const prodNameStr = newRow.ProductName || '';
                    const isExact = (item.sapMatchMethod === 'exact' || item.sapMatchMethod === 'suffix' || item.sapMatchMethod === 'monthShift');
                    const badgeText = isExact ? '(🔗확정결합)' : '(🔗추정결합)';
                    if (item.sapMatchMethod === 'monthShift') { newRow.SapMonth = item.sapMonth; newRow.MonthShift = `${row.Month} → ${item.sapMonth}`; }
                    if (!prodNameStr.includes('(🔗확정결합)') && !prodNameStr.includes('(🔗추정결합)') && !prodNameStr.includes('(🔗결합)')) {
                        newRow.ProductName = prodNameStr + ' ' + badgeText;
                    }
                    applySapActualIdentity(newRow, 'ProductName', 'UnmappedModel', sapMatch, isExact);
                    
                    if (sapMatch.Ver) {
                        let foundSite = null;
                        const cleanVer = (sapMatch.Ver || '').trim().toUpperCase();
                        for (const [verPrefix, siteName] of Object.entries(manualSiteMap)) {
                            const cleanPrefix = verPrefix.trim().toUpperCase();
                            if (cleanPrefix && cleanVer.startsWith(cleanPrefix)) {
                                foundSite = siteName;
                                break;
                            }
                        }
                        if (foundSite) {
                            newRow.LineName = foundSite;
                        }
                    }
                }
                newUnusedData.push(newRow);
            });

            return { rawData: newRawData, unusedData: newUnusedData };
        }

        function joinSapDetails(isAuto = false) {
            if (!isAuto) {
                if (!confirm('현재 분석 결과에 SAP 상세 정보를 결합하시겠습니까?\n모든 데이터가 수량 단위에서 시리얼 단위(1:1)로 전환됩니다.')) return;
            }

            const joined = performSapJoin(originalRawData, originalUnusedData, sapData);
            rawData = joined.rawData;
            unusedData = joined.unusedData;

            if (!isAuto) {
                alert('결합이 완료되었습니다. 테이블 컬럼이 확장되었습니다.');
            }
            


            populateFilters();
            applyFilters();
        }

        function showToast(message) {
            let toast = document.getElementById('copy-toast');
            if (!toast) {
                toast = document.createElement('div');
                toast.id = 'copy-toast';
                toast.style.position = 'fixed';
                toast.style.bottom = '20px';
                toast.style.right = '20px';
                toast.style.background = 'rgba(15, 23, 42, 0.9)';
                toast.style.color = '#fff';
                toast.style.padding = '10px 20px';
                toast.style.borderRadius = '8px';
                toast.style.boxShadow = '0 10px 15px -3px rgba(0, 0, 0, 0.3)';
                toast.style.zIndex = '9999';
                toast.style.fontFamily = 'sans-serif';
                toast.style.fontSize = '0.9rem';
                toast.style.transition = 'opacity 0.3s, transform 0.3s';
                toast.style.opacity = '0';
                toast.style.transform = 'translateY(10px)';
                document.body.appendChild(toast);
            }
            toast.textContent = message;
            toast.style.opacity = '1';
            toast.style.transform = 'translateY(0)';
            
            clearTimeout(toast.timeoutId);
            toast.timeoutId = setTimeout(() => {
                toast.style.opacity = '0';
                toast.style.transform = 'translateY(10px)';
            }, 1500);
        }

        function copySalesDocs() {
            const salesDocs = filteredData
                .map(row => (row.SalesDoc || '').toString().trim())
                .filter(val => val && val !== '-');
            
            const uniqueSalesDocs = [...new Set(salesDocs)];
            
            if (uniqueSalesDocs.length === 0) {
                alert('복사할 SALES DOC 데이터가 없습니다.');
                return;
            }
            
            const textToCopy = uniqueSalesDocs.join('\n');
            const successMsg = `📋 총 ${uniqueSalesDocs.length}건의 고유 SALES DOC 번호가 클립보드에 복사되었습니다!\n\n[복사된 목록 첫 3건]:\n${uniqueSalesDocs.slice(0, 3).join('\n')}\n...`;
            
            if (navigator.clipboard && navigator.clipboard.writeText) {
                navigator.clipboard.writeText(textToCopy).then(() => {
                    alert(successMsg);
                }).catch(err => {
                    console.error('클립보드 복사 실패, Fallback 실행:', err);
                    fallbackCopyText(textToCopy, successMsg);
                });
            } else {
                fallbackCopyText(textToCopy, successMsg);
            }
        }

        function fallbackCopyText(text, successMessage = null, useToast = false) {
            const textArea = document.createElement('textarea');
            textArea.value = text;
            textArea.style.position = 'fixed';
            textArea.style.top = '0';
            textArea.style.left = '0';
            textArea.style.opacity = '0';
            document.body.appendChild(textArea);
            textArea.focus();
            textArea.select();
            try {
                const successful = document.execCommand('copy');
                if (successful) {
                    if (successMessage) {
                        if (useToast) {
                            showToast(successMessage);
                        } else {
                            alert(successMessage);
                        }
                    }
                } else {
                    alert('클립보드 복사에 실패했습니다.');
                }
            } catch (err) {
                console.error('Fallback 복사 실패:', err);
                alert('클립보드 복사에 실패했습니다.');
            }
            document.body.removeChild(textArea);
        }

        let isSelecting = false;
        let activeSelectTable = null;
        let activeSelectTbody = null;
        let startCell = { rowIndex: -1, colIndex: -1 };
        let endCell = { rowIndex: -1, colIndex: -1 };

        let autoScrollSpeed = { x: 0, y: 0 };
        let lastMouseCoords = { x: 0, y: 0 };
        let autoScrollFrameId = null;

        function getTableGrid(tbody) {
            const grid = [];
            const rows = Array.from(tbody.rows);
            
            rows.forEach(() => {
                grid.push([]);
            });
            
            rows.forEach((row, rIdx) => {
                let cIdx = 0;
                Array.from(row.cells).forEach(cell => {
                    while (grid[rIdx][cIdx] !== undefined) {
                        cIdx++;
                    }
                    
                    const rowspan = parseInt(cell.getAttribute('rowspan')) || 1;
                    const colspan = parseInt(cell.getAttribute('colspan')) || 1;
                    
                    for (let r = 0; r < rowspan; r++) {
                        for (let c = 0; c < colspan; c++) {
                            const targetRow = rIdx + r;
                            const targetCol = cIdx + c;
                            if (grid[targetRow]) {
                                grid[targetRow][targetCol] = cell;
                            }
                        }
                    }
                    cIdx += colspan;
                });
            });
            
            return grid;
        }

        function startAutoScrollLoop() {
            if (autoScrollFrameId) return;

            const loop = () => {
                if (!isSelecting || !activeSelectTable || !activeSelectTbody) {
                    autoScrollFrameId = null;
                    return;
                }

                const container = activeSelectTable.closest('.table-container');
                if (container) {
                    let scrolled = false;
                    if (autoScrollSpeed.x !== 0) {
                        container.scrollLeft += autoScrollSpeed.x;
                        scrolled = true;
                    }
                    if (autoScrollSpeed.y !== 0) {
                        container.scrollTop += autoScrollSpeed.y;
                        scrolled = true;
                    }

                    if (scrolled && lastMouseCoords) {
                        const elem = document.elementFromPoint(lastMouseCoords.x, lastMouseCoords.y);
                        const td = elem?.closest('td');
                        if (td && td.closest('tbody') === activeSelectTbody) {
                            const grid = getTableGrid(activeSelectTbody);
                            let rowIndex = -1;
                            let colIndex = -1;

                            for (let r = 0; r < grid.length; r++) {
                                const cIdx = grid[r].indexOf(td);
                                if (cIdx !== -1) {
                                    rowIndex = r;
                                    colIndex = cIdx;
                                    break;
                                }
                            }

                            if (rowIndex !== -1 && colIndex !== -1) {
                                endCell = { rowIndex, colIndex };
                                updateSelectionVisuals();
                            }
                        }
                    }
                }

                autoScrollFrameId = requestAnimationFrame(loop);
            };
            autoScrollFrameId = requestAnimationFrame(loop);
        }

        function initCellSelection() {
            const handleMouseDown = (e, tableId, tbodyId) => {
                const td = e.target.closest('td');
                if (!td) return;

                if (e.target.closest('.row-move-btn')) {
                    return;
                }

                const table = document.getElementById(tableId);
                const tbody = document.getElementById(tbodyId);
                if (!table || !tbody) return;

                const grid = getTableGrid(tbody);
                let rowIndex = -1;
                let colIndex = -1;

                for (let r = 0; r < grid.length; r++) {
                    const cIdx = grid[r].indexOf(td);
                    if (cIdx !== -1) {
                        rowIndex = r;
                        colIndex = cIdx;
                        break;
                    }
                }

                const minAllowedCol = (tableId === 'summary-table' || tableId === 'pivot-table') ? 1 : 0;
                if (colIndex < minAllowedCol) {
                    return;
                }

                clearCellSelection();

                activeSelectTable = table;
                activeSelectTbody = tbody;

                if (rowIndex !== -1 && colIndex !== -1) {
                    isSelecting = true;
                    startCell = { rowIndex, colIndex };
                    endCell = { rowIndex, colIndex };
                    lastMouseCoords = { x: e.clientX, y: e.clientY };
                    updateSelectionVisuals();
                    startAutoScrollLoop();
                }
            };

            const handleMouseMove = (e) => {
                if (!isSelecting || !activeSelectTbody || !activeSelectTable) return;
                lastMouseCoords = { x: e.clientX, y: e.clientY };

                const td = e.target.closest('td');
                if (!td || td.closest('tbody') !== activeSelectTbody) return;

                const grid = getTableGrid(activeSelectTbody);
                let rowIndex = -1;
                let colIndex = -1;

                for (let r = 0; r < grid.length; r++) {
                    const cIdx = grid[r].indexOf(td);
                    if (cIdx !== -1) {
                        rowIndex = r;
                        colIndex = cIdx;
                        break;
                    }
                }

                if (rowIndex !== -1 && colIndex !== -1) {
                    const minAllowedCol = (activeSelectTable.id === 'summary-table' || activeSelectTable.id === 'pivot-table') ? 1 : 0;
                    endCell = { rowIndex, colIndex: Math.max(minAllowedCol, colIndex) };
                    updateSelectionVisuals();
                }
            };

            const handleGlobalMouseMove = (e) => {
                if (!isSelecting || !activeSelectTable) {
                    autoScrollSpeed = { x: 0, y: 0 };
                    return;
                }

                lastMouseCoords = { x: e.clientX, y: e.clientY };

                const container = activeSelectTable.closest('.table-container');
                if (!container) return;

                const rect = container.getBoundingClientRect();
                const edgeSize = 40; 
                const maxSpeed = 15; 

                let speedX = 0;
                let speedY = 0;

                if (e.clientX > rect.right - edgeSize) {
                    const ratio = Math.min(1, (e.clientX - (rect.right - edgeSize)) / edgeSize);
                    speedX = Math.max(2, ratio * maxSpeed);
                } else if (e.clientX < rect.left + edgeSize) {
                    const ratio = Math.min(1, ((rect.left + edgeSize) - e.clientX) / edgeSize);
                    speedX = -Math.max(2, ratio * maxSpeed);
                }

                if (e.clientY > rect.bottom - edgeSize) {
                    const ratio = Math.min(1, (e.clientY - (rect.bottom - edgeSize)) / edgeSize);
                    speedY = Math.max(2, ratio * maxSpeed);
                } else if (e.clientY < rect.top + edgeSize) {
                    const ratio = Math.min(1, ((rect.top + edgeSize) - e.clientY) / edgeSize);
                    speedY = -Math.max(2, ratio * maxSpeed);
                }

                autoScrollSpeed = { x: speedX, y: speedY };
            };

            const mainTbody = document.getElementById('table-body');
            const summaryTbody = document.getElementById('summary-body');
            const pivotTbody = document.getElementById('pivot-body');

            if (mainTbody) {
                mainTbody.addEventListener('mousedown', (e) => handleMouseDown(e, 'data-table', 'table-body'));
            }
            if (summaryTbody) {
                summaryTbody.addEventListener('mousedown', (e) => handleMouseDown(e, 'summary-table', 'summary-body'));
            }
            if (pivotTbody) {
                pivotTbody.addEventListener('mousedown', (e) => handleMouseDown(e, 'pivot-table', 'pivot-body'));
            }
            const compTbody = document.getElementById('component-body');
            if (compTbody) {
                compTbody.addEventListener('mousedown', (e) => handleMouseDown(e, 'component-table', 'component-body'));
            }
            document.getElementById('component-table')?.addEventListener('mousemove', handleMouseMove);

            document.getElementById('data-table')?.addEventListener('mousemove', handleMouseMove);
            document.getElementById('summary-table')?.addEventListener('mousemove', handleMouseMove);
            document.getElementById('pivot-table')?.addEventListener('mousemove', handleMouseMove);
            document.addEventListener('mousemove', handleGlobalMouseMove);

            document.addEventListener('mouseup', () => {
                isSelecting = false;
                autoScrollSpeed = { x: 0, y: 0 };
            });

            document.addEventListener('mousedown', (e) => {
                if (activeSelectTable && !e.target.closest('#' + activeSelectTable.id)) {
                    clearCellSelection();
                }
            });

            document.addEventListener('keydown', (e) => {
                const activeEl = document.activeElement;
                if (activeEl && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA')) {
                    return;
                }

                const isArrowKey = ['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(e.key);
                if (isArrowKey && activeSelectTbody && activeSelectTable && startCell.rowIndex !== -1) {
                    e.preventDefault();
                    const grid = getTableGrid(activeSelectTbody);
                    const maxRows = grid.length;
                    const maxCols = maxRows > 0 ? grid[0].length : 0;
                    if (maxRows === 0 || maxCols === 0) return;

                    const minAllowedCol = (activeSelectTable.id === 'summary-table' || activeSelectTable.id === 'pivot-table') ? 1 : 0;

                    // Moving target cell
                    let target = e.shiftKey ? { ...endCell } : { ...startCell };

                    if (e.key === 'ArrowUp') {
                        target.rowIndex = Math.max(0, target.rowIndex - 1);
                    } else if (e.key === 'ArrowDown') {
                        target.rowIndex = Math.min(maxRows - 1, target.rowIndex + 1);
                    } else if (e.key === 'ArrowLeft') {
                        target.colIndex = Math.max(minAllowedCol, target.colIndex - 1);
                    } else if (e.key === 'ArrowRight') {
                        target.colIndex = Math.min(maxCols - 1, target.colIndex + 1);
                    }

                    if (e.shiftKey) {
                        endCell = target;
                    } else {
                        startCell = target;
                        endCell = { ...target };
                    }
                    updateSelectionVisuals();
                    
                    // Scroll target cell into view
                    const targetCell = grid[target.rowIndex][target.colIndex];
                    if (targetCell) {
                        targetCell.scrollIntoView({ block: 'nearest', inline: 'nearest' });
                        if (activeSelectTable.id === 'data-table') {
                            const trEl = targetCell.closest('tr');
                            if (trEl && trEl._row) selectMainRow(trEl._row, trEl);
                        } else if (activeSelectTable.id === 'component-table') {
                            markSelectedTr(targetCell.closest('tr'));
                        }
                    }
                    return;
                }

                if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c') {
                    const selectedCells = document.querySelectorAll('td.selected-cell');
                    if (selectedCells.length === 0) return;

                    e.preventDefault();

                    const rowsMap = {};
                    const grid = getTableGrid(activeSelectTbody);

                    selectedCells.forEach(cell => {
                        let rIdx = -1;
                        let cIdx = -1;
                        for (let r = 0; r < grid.length; r++) {
                            const colIdx = grid[r].indexOf(cell);
                            if (colIdx !== -1) {
                                rIdx = r;
                                cIdx = colIdx;
                                break;
                            }
                        }
                        if (rIdx !== -1 && cIdx !== -1) {
                            if (!rowsMap[rIdx]) rowsMap[rIdx] = [];
                            rowsMap[rIdx].push({ cIdx, text: cell.textContent.trim() });
                        }
                    });

                    const sortedRowKeys = Object.keys(rowsMap).sort((a, b) => parseInt(a) - parseInt(b));
                    const textLines = sortedRowKeys.map(rIdx => {
                        const rowCells = rowsMap[rIdx];
                        rowCells.sort((a, b) => a.cIdx - b.cIdx);
                        
                        // Filter duplicates that occur due to rowspan span mapping
                        const seenCells = new Set();
                        const uniqueCells = [];
                        rowCells.forEach(c => {
                            if (!seenCells.has(c.cIdx)) {
                                seenCells.add(c.cIdx);
                                uniqueCells.push(c);
                            }
                        });

                        return uniqueCells.map(c => c.text).join('\t');
                    });

                    const textToCopy = textLines.join('\n');

                    const successMsg = `📋 선택한 ${selectedCells.length}개 셀이 클립보드에 복사되었습니다.`;
                    if (navigator.clipboard && navigator.clipboard.writeText) {
                        navigator.clipboard.writeText(textToCopy).then(() => {
                            showToast(successMsg);
                        }).catch(err => {
                            console.error('클립보드 복사 실패:', err);
                            fallbackCopyText(textToCopy, successMsg, true);
                        });
                    } else {
                        fallbackCopyText(textToCopy, successMsg, true);
                    }
                }
            });
        }

        function updateSelectionVisuals() {
            if (!activeSelectTbody) return;

            const grid = getTableGrid(activeSelectTbody);

            const minRow = Math.min(startCell.rowIndex, endCell.rowIndex);
            const maxRow = Math.max(startCell.rowIndex, endCell.rowIndex);
            const minCol = Math.min(startCell.colIndex, endCell.colIndex);
            const maxCol = Math.max(startCell.colIndex, endCell.colIndex);

            // Clear class selection on all cells first
            Array.from(activeSelectTbody.rows).forEach(row => {
                Array.from(row.cells).forEach(cell => {
                    cell.classList.remove('selected-cell');
                });
            });

            // Add selected-cell class based on grid coverage
            for (let r = minRow; r <= maxRow; r++) {
                if (!grid[r]) continue;
                for (let c = minCol; c <= maxCol; c++) {
                    const cell = grid[r][c];
                    if (cell && cell.tagName === 'TD') {
                        cell.classList.add('selected-cell');
                    }
                }
            }
        }

        function clearCellSelection() {
            const selected = document.querySelectorAll('td.selected-cell');
            selected.forEach(c => c.classList.remove('selected-cell'));
            startCell = { rowIndex: -1, colIndex: -1 };
            endCell = { rowIndex: -1, colIndex: -1 };
            activeSelectTable = null;
            activeSelectTbody = null;
        }



        function updateServerStatusBadge(connected) {
            const badge = document.getElementById('server-status-badge');
            const text = document.getElementById('server-status-text');
            const dot = document.getElementById('server-status-dot');
            if (!badge || !text || !dot) return;
            if (connected) {
                badge.style.background = 'rgba(16, 185, 129, 0.2)';
                badge.style.borderColor = 'rgba(52, 211, 153, 0.4)';
                badge.style.color = '#34d399';
                dot.style.background = '#10b981';
                text.textContent = '서버 연결 정상';
            } else {
                badge.style.background = 'rgba(239, 68, 68, 0.2)';
                badge.style.borderColor = 'rgba(248, 113, 113, 0.4)';
                badge.style.color = '#f87171';
                dot.style.background = '#ef4444';
                text.textContent = '서버 연결 끊김';
            }
        }

        async function sendHeartbeat() {
            try {
                const res = await fetch('/api/heartbeat', { method: 'POST' });
                if (res.ok) {
                    updateServerStatusBadge(true);
                } else {
                    updateServerStatusBadge(false);
                }
            } catch (e) {
                updateServerStatusBadge(false);
            }
        }

        window.addEventListener('DOMContentLoaded', () => {
            // Heartbeat system to keep server alive & monitor status
            sendHeartbeat();
            setInterval(sendHeartbeat, 5000);

            // Tab visibility change or window focus: immediately refresh connection
            document.addEventListener('visibilitychange', () => {
                if (document.visibilityState === 'visible') {
                    sendHeartbeat();
                }
            });
            window.addEventListener('focus', () => {
                sendHeartbeat();
            });

            extractBtn.disabled = true;
            updateThemeButton(localStorage.getItem('mps_theme') || 'dark');
            loadSiteMaster();
            initCellSelection();
            fetchSapSyncStatus();

            // Restore summary view options
            try {
                const savedSummaryOpts = JSON.parse(localStorage.getItem('mps_summary_view_opts') || 'null');
                if (savedSummaryOpts) {
                    const showDivEl = document.getElementById('summary-show-div');
                    const showGroupEl = document.getElementById('summary-show-group');
                    const showModelEl = document.getElementById('summary-show-model');
                    const showSiteEl = document.getElementById('summary-show-site');
                    const showMonthEl = document.getElementById('summary-show-month');
                    if (showDivEl && typeof savedSummaryOpts.showDiv === 'boolean') showDivEl.checked = savedSummaryOpts.showDiv;
                    if (showGroupEl && typeof savedSummaryOpts.showGroup === 'boolean') showGroupEl.checked = savedSummaryOpts.showGroup;
                    if (showModelEl && typeof savedSummaryOpts.showModel === 'boolean') showModelEl.checked = savedSummaryOpts.showModel;
                    if (showSiteEl && typeof savedSummaryOpts.showSite === 'boolean') showSiteEl.checked = savedSummaryOpts.showSite;
                    if (showMonthEl && typeof savedSummaryOpts.showMonth === 'boolean') showMonthEl.checked = savedSummaryOpts.showMonth;
                }
            } catch (e) {}
            updateSummaryMergeButtonUI();
            renderPivotGroupList();
            
            // Restore active tab from localStorage
            let savedTab = localStorage.getItem('mps_active_tab') || 'main';
            if (savedTab === 'pivot') {
                savedTab = 'summary';
                localStorage.setItem('mps_active_tab', 'summary');
            }
            currentTab = savedTab;
            
            if (tabMain) tabMain.classList.toggle('active', currentTab === 'main');
            if (tabSummary) tabSummary.classList.toggle('active', currentTab === 'summary');
            
            // 초기 인증 상태 및 서버 공유 사이트 마스터를 먼저 확인한 뒤 파일 추출 진행
            checkAuthStatus().catch(() => {})
                .then(() => loadUserPreferences().catch(() => {}))
                .then(() => fetchSavedMpsFiles())
                .then(() => {
                    if (!savedMpsFiles || savedMpsFiles.length === 0) return;
                    const lastSavedFile = localStorage.getItem('lastMpsFilename');
                    const newest = savedMpsFiles[0].filename;
                    let seenNewest = null;
                    try { seenNewest = localStorage.getItem('mps_seen_newest'); } catch (e) {}
                    try { localStorage.setItem('mps_seen_newest', newest); } catch (e) {}
                    const hasLast = lastSavedFile && savedMpsFiles.some(f => f.filename === lastSavedFile);
                    // 지난번 접속 이후 새 MPS가 등록됐으면 최신 계획을 자동으로 엶 (예전 파일에 머무르지 않게)
                    if (hasLast && seenNewest === newest) {
                        selectSavedFile(lastSavedFile);
                    } else {
                        selectSavedFile(newest);
                        if (hasLast && lastSavedFile !== newest && seenNewest) {
                            setTimeout(() => showToast(`📄 새 계획 ${newest.replace(/\.xlsx$/i, '')}이 등록되어 자동으로 열었습니다.`), 1500);
                        }
                    }
                    startExtraction();
                });
        });

        function shutdownServer() {
            if (!currentAuth.isAdmin) {
                alert('서버 종료 권한이 없습니다. (관리자 전용 기능)');
                return;
            }
            if (confirm("대시보드 서버를 완전히 종료하시겠습니까? (종료 후에는 페이지 재로드 불가)")) {
                fetch('/api/shutdown', { 
                    method: 'POST',
                    headers: getAdminHeaders()
                })
                    .then(res => res.json())
                    .then(data => {
                        if (data.success) {
                            alert("서버가 종료되었습니다. 브라우저 창을 닫으셔도 됩니다.");
                            window.close();
                        } else {
                            alert("오류: " + (data.error || '종료 실패'));
                        }
                    })
                    .catch(err => {
                        console.error('Error shutting down:', err);
                        alert("서버 종료 처리 중 오류가 발생했거나 이미 종료되었습니다.");
                    });
            }
        }

        // ========== Pretty Excel Export (xlsx-js-style) ==========
        function exportToExcel() {
            const now = new Date();
            const dateStr = now.getFullYear() + 
                            String(now.getMonth() + 1).padStart(2, '0') + 
                            String(now.getDate()).padStart(2, '0') + "_" + 
                            String(now.getHours()).padStart(2, '0') + 
                            String(now.getMinutes()).padStart(2, '0') + 
                            String(now.getSeconds()).padStart(2, '0');

            if (currentTab === 'pivot') {
                const table = document.getElementById('pivot-table');
                if (!table) {
                    alert("내보낼 피벗 데이터가 없습니다.");
                    return;
                }
                const ws = XLSX.utils.table_to_sheet(table);

                // Find average columns by header text
                const avgCols = new Set();
                Object.keys(ws).forEach(key => {
                    if (key.startsWith('!')) return;
                    const r = parseInt(key.replace(/[^0-9]/g, '')) || 0;
                    if (r === 1 && ws[key].v === '월평균') {
                        avgCols.add(key.replace(/[0-9]/g, ''));
                    }
                });

                // Apply styling to sheet cells
                Object.keys(ws).forEach(key => {
                    if (key.startsWith('!')) return;
                    
                    ws[key].s = {
                        font: { name: "맑은 고딕", sz: 10 },
                        alignment: { vertical: "center", horizontal: "center" },
                        border: {
                            top: { style: "thin", color: { rgb: "CBD5E1" } },
                            bottom: { style: "thin", color: { rgb: "CBD5E1" } },
                            left: { style: "thin", color: { rgb: "CBD5E1" } },
                            right: { style: "thin", color: { rgb: "CBD5E1" } }
                        }
                    };

                    const val = ws[key].v;
                    const cellRef = key;
                    const colLetter = cellRef.replace(/[0-9]/g, '');
                    const rowNum = parseInt(cellRef.replace(/[^0-9]/g, '')) || 0;

                    if (rowNum === 1) {
                        ws[key].s.fill = {
                            fgColor: { rgb: "F1F5F9" }
                        };
                        ws[key].s.font.bold = true;
                    } else if (typeof val === 'number') {
                        ws[key].t = 'n';
                        ws[key].z = (avgCols.has(colLetter) || !Number.isInteger(val)) ? '#,##0.0' : '#,##0';
                    }
                });

                // Auto-fit column widths
                const colWidths = {};
                Object.keys(ws).forEach(key => {
                    if (key.startsWith('!')) return;
                    const colLetter = key.replace(/[0-9]/g, '');
                    const val = ws[key].v;
                    const strLen = val ? val.toString().length : 0;
                    colWidths[colLetter] = Math.max(colWidths[colLetter] || 10, strLen + 4);
                });
                ws['!cols'] = Object.keys(colWidths).map(col => ({ wch: Math.min(colWidths[col], 40) }));

                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, "나만의 피벗테이블");
                
                const filename = `MPS_Pivot_${dateStr}.xlsx`;
                XLSX.writeFile(wb, filename);
                return;
            }

            if (currentTab === 'summary') {
                const table = document.getElementById('summary-table');
                if (!table) {
                    alert("내보낼 요약 데이터가 없습니다.");
                    return;
                }
                const ws = XLSX.utils.table_to_sheet(table);

                // Find the maximum row number to identify the bottom total row, and identify average columns
                let maxRow = 0;
                const avgCols = new Set();
                Object.keys(ws).forEach(key => {
                    if (key.startsWith('!')) return;
                    const r = parseInt(key.replace(/[^0-9]/g, '')) || 0;
                    if (r > maxRow) maxRow = r;
                    if ((r === 1 || r === 2) && typeof ws[key].v === 'string' && ws[key].v.includes('평균')) {
                        avgCols.add(key.replace(/[0-9]/g, ''));
                    }
                });
                
                // Apply styling to sheet cells
                Object.keys(ws).forEach(key => {
                    if (key.startsWith('!')) return;
                    
                    const cellRef = key;
                    const colLetter = cellRef.replace(/[0-9]/g, '');
                    const rowNum = parseInt(cellRef.replace(/[^0-9]/g, '')) || 0;
                    const isAvgCol = avgCols.has(colLetter);
                    
                    ws[key].s = {
                        font: { name: "맑은 고딕", sz: 10 },
                        alignment: { vertical: "center" },
                        border: {
                            top: { style: "thin", color: { rgb: "CBD5E1" } },
                            bottom: { style: "thin", color: { rgb: "CBD5E1" } },
                            left: { style: "thin", color: { rgb: "CBD5E1" } },
                            right: { style: "thin", color: { rgb: "CBD5E1" } }
                        }
                    };

                    let val = ws[key].v;
                    let isChangedModel = false;
                    if (typeof val === 'string' && val.includes('●')) {
                        val = val.replace('●', '').trim();
                        ws[key].v = val;
                        if (ws[key].w !== undefined) ws[key].w = val;
                        isChangedModel = true;
                    }
                    const isHeader = rowNum === 1 || (window.compareMode && rowNum === 2);
                    const isTotalRow = rowNum === maxRow && maxRow > 2;

                    if (isHeader) {
                        ws[key].s.font.bold = true;
                        ws[key].s.font.color = { rgb: "FFFFFF" };
                        ws[key].s.fill = {
                            patternType: "solid",
                            fgColor: { rgb: "1E293B" }
                        };
                        ws[key].s.alignment.horizontal = "center";
                    } else if (isTotalRow) {
                        ws[key].s.font.bold = true;
                        ws[key].s.fill = {
                            patternType: "solid",
                            fgColor: { rgb: "EFF6FF" } // Soft blue for bottom total row
                        };
                        
                        if (typeof val === 'number') {
                            ws[key].s.alignment.horizontal = "right";
                            ws[key].t = 'n';
                            ws[key].z = (isAvgCol || !Number.isInteger(val)) ? '#,##0.0' : '#,##0';
                        } else if (typeof val === 'string') {
                            if (val.startsWith('+')) {
                                ws[key].s.font.color = { rgb: "10B981" };
                                ws[key].s.alignment.horizontal = "right";
                            } else if (val.startsWith('-') && val !== '-') {
                                ws[key].s.font.color = { rgb: "EF4444" };
                                ws[key].s.alignment.horizontal = "right";
                            } else if (/^\d+(\.\d+)?$/.test(val)) {
                                ws[key].s.alignment.horizontal = "right";
                                ws[key].t = 'n';
                                ws[key].z = (isAvgCol || val.includes('.')) ? '#,##0.0' : '#,##0';
                                ws[key].v = parseFloat(val);
                            } else {
                                ws[key].s.alignment.horizontal = "center";
                            }
                        }
                    } else {
                        // Zebra striping for even rows
                        if (rowNum % 2 === 0) {
                            ws[key].s.fill = {
                                patternType: "solid",
                                fgColor: { rgb: "F8FAFC" }
                            };
                        }

                        // Formatter
                        if (typeof val === 'number') {
                            ws[key].s.alignment.horizontal = "right";
                            ws[key].t = 'n';
                            ws[key].z = (isAvgCol || !Number.isInteger(val)) ? '#,##0.0' : '#,##0';
                        } else if (typeof val === 'string') {
                            if (val.startsWith('+')) {
                                ws[key].s.font.color = { rgb: "10B981" };
                                ws[key].s.font.bold = true;
                                ws[key].s.alignment.horizontal = "right";
                            } else if (val.startsWith('-') && val !== '-') {
                                ws[key].s.font.color = { rgb: "EF4444" };
                                ws[key].s.font.bold = true;
                                ws[key].s.alignment.horizontal = "right";
                            } else if (val === '-') {
                                ws[key].s.alignment.horizontal = "center";
                                ws[key].s.font.color = { rgb: "94A3B8" };
                            } else if (/^\d+(\.\d+)?$/.test(val)) {
                                ws[key].s.alignment.horizontal = "right";
                                ws[key].t = 'n';
                                ws[key].z = (isAvgCol || val.includes('.')) ? '#,##0.0' : '#,##0';
                                ws[key].v = parseFloat(val);
                            } else if (val === '합계' || val === '월평균' || val === 'A합' || val === 'B합' || val === 'A평균' || val === 'B평균' || val === 'Δ') {
                                ws[key].s.alignment.horizontal = "center";
                                ws[key].s.font.bold = true;
                            } else {
                                ws[key].s.alignment.horizontal = "left";
                            }
                        }

                        if (isChangedModel) {
                            ws[key].s.font.color = { rgb: "EA580C" }; // 진한 주황색 (Dark Orange)
                            ws[key].s.font.bold = false;
                        }
                    }
                });

                // Auto-fit column widths
                const colWidths = {};
                Object.keys(ws).forEach(key => {
                    if (key.startsWith('!')) return;
                    const colLetter = key.replace(/[0-9]/g, '');
                    const val = ws[key].v;
                    const strLen = val ? val.toString().length : 0;
                    colWidths[colLetter] = Math.max(colWidths[colLetter] || 10, strLen + 4);
                });
                ws['!cols'] = Object.keys(colWidths).map(col => ({ wch: Math.min(colWidths[col], 40) }));

                const wb = XLSX.utils.book_new();
                const sheetName = window.compareMode ? "계획 비교 결과" : "요약 대시보드";
                XLSX.utils.book_append_sheet(wb, ws, sheetName);
                
                const filename = window.compareMode ? `MPS_Comparison_${dateStr}.xlsx` : `MPS_Summary_${dateStr}.xlsx`;
                XLSX.writeFile(wb, filename);
                return;
            }

            if (!filteredData || filteredData.length === 0) {
                alert("내보낼 데이터가 없습니다.");
                return;
            }

            // 1. Prepare data (Main List tab)
            const activeHeaders = userVisibleHeaders;
            const labels = headerLabels;

            // Header row
            const headerRow = activeHeaders.map(h => labels[h] || h);
            
            // Body rows
            const bodyRows = filteredData.map(row => {
                return activeHeaders.map(h => {
                    let val = row[h];
                    if (row.isUnmapped) {
                        if (h === 'Model') val = row['UnmappedModel'] || row['Model'];
                        if (h === 'Product') val = row['ProductName'] || row['Product'];
                        if (h === 'Code') val = row['ModelCode'] || row['Code'];
                    }
                    if (val === undefined || val === null || val === '-') {
                        return '';
                    }
                    if (h === 'Qty') {
                        return parseInt(val) || 0;
                    }
                    if (h === 'Month') {
                        const mNum = parseInt(val.toString().replace(/[^0-9]/g, ''));
                        return !isNaN(mNum) ? mNum : val.toString().trim();
                    }
                    return val.toString().trim();
                });
            });

            const allRows = [headerRow, ...bodyRows];

            // 2. Create worksheet
            const ws = XLSX.utils.aoa_to_sheet(allRows);

            // 3. Apply Styling
            const headerBgColor = "1E293B"; // Dark Slate
            const headerTextColor = "FFFFFF";
            const zebraColor = "F8FAFC"; // Very light blue/gray
            const borderColor = "CBD5E1"; // Light gray border
            
            const totalCols = activeHeaders.length;
            const totalRows = allRows.length;

            const colWidths = new Array(totalCols).fill(10); // Minimum 10 width

            // Helper to calculate string visual length (Korean = 2.2, ASCII = 1)
            const getVisualLength = (val) => {
                if (val === undefined || val === null) return 0;
                const str = val.toString();
                let len = 0;
                for (let i = 0; i < str.length; i++) {
                    if (str.charCodeAt(i) > 255) len += 2.2;
                    else len += 1;
                }
                return len;
            };

            // Helper to convert index to col letter
            const getColLetter = (idx) => {
                let letter = '';
                let temp = idx;
                while (temp >= 0) {
                    letter = String.fromCharCode((temp % 26) + 65) + letter;
                    temp = Math.floor(temp / 26) - 1;
                }
                return letter;
            };

            // Style each cell
            for (let r = 0; r < totalRows; r++) {
                const isHeader = r === 0;
                const isZebra = r % 2 === 0 && r > 0;

                for (let c = 0; c < totalCols; c++) {
                    const cellRef = getColLetter(c) + (r + 1);
                    if (!ws[cellRef]) continue;

                    const headerKey = activeHeaders[c];
                    const rawVal = allRows[r][c];

                    // Track width
                    const valLen = getVisualLength(rawVal);
                    if (valLen > colWidths[c]) {
                        colWidths[c] = valLen;
                    }

                    // Cell styling object
                    const s = {
                        font: {
                            name: "맑은 고딕",
                            sz: 10,
                            bold: isHeader
                        },
                        alignment: {
                            vertical: "center"
                        },
                        border: {
                            top: { style: "thin", color: { rgb: borderColor } },
                            bottom: { style: "thin", color: { rgb: borderColor } },
                            left: { style: "thin", color: { rgb: borderColor } },
                            right: { style: "thin", color: { rgb: borderColor } }
                        }
                    };

                    // Header specific styling
                    if (isHeader) {
                        s.fill = {
                            patternType: "solid",
                            fgColor: { rgb: headerBgColor }
                        };
                        s.font.color = { rgb: headerTextColor };
                        s.alignment.horizontal = "center";
                    } else {
                        // Zebra styling
                        if (isZebra) {
                            s.fill = {
                                patternType: "solid",
                                fgColor: { rgb: zebraColor }
                            };
                        }

                        // Alignments
                        if (['Month', 'Site', 'RPM', 'Code', 'StartDate'].includes(headerKey)) {
                            s.alignment.horizontal = "center";
                            if (headerKey === 'Month' && typeof rawVal === 'number') {
                                ws[cellRef].t = 'n'; // Number type
                                ws[cellRef].z = '0"월"'; // Formatting as "9월", "10월"
                            }
                        } else if (headerKey === 'Qty') {
                            s.alignment.horizontal = "right";
                            ws[cellRef].t = 'n'; // Number type
                            ws[cellRef].z = '#,##0'; // Formatting
                        } else {
                            s.alignment.horizontal = "left";
                        }
                    }

                    ws[cellRef].s = s;
                }
            }

            // Set Column Widths (add safety margin of 3)
            ws['!cols'] = colWidths.map(w => ({ wch: Math.min(Math.max(w + 3, 10), 50) }));

            // Add Auto Filter
            const lastColLetter = getColLetter(totalCols - 1);
            ws['!autofilter'] = { ref: `A1:${lastColLetter}${totalRows}` };

            // Freeze Header Row
            ws['!views'] = [
                {
                    state: "frozen",
                    ySplit: 1,
                    topLeftCell: "A2",
                    activePane: "bottomLeft"
                }
            ];

            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "생산 실적 매칭 결과");

            const filename = `MPS_Matching_${dateStr}.xlsx`;
            XLSX.writeFile(wb, filename);
        }

        // ========== Pivot Table Implementation ==========
        // Default groups
        const defaultGroups = [
            {
                name: "P700 스핀들 공유",
                models: ["P700M 3축 A60", "P700", "P700LM", "P700XL"]
            }
        ];

        // Initialize custom groups
        let storedGroups = localStorage.getItem('mps_custom_model_groups');
        if (storedGroups) {
            window.pivotCustomGroups = JSON.parse(storedGroups);
        } else {
            window.pivotCustomGroups = defaultGroups;
            localStorage.setItem('mps_custom_model_groups', JSON.stringify(defaultGroups));
        }

        function renderPivotGroupList() {
            const list = document.getElementById('pivot-group-list');
            const summaryList = document.getElementById('summary-group-list');
            if (list) list.innerHTML = '';
            if (summaryList) summaryList.innerHTML = '';
            
            window.pivotCustomGroups.forEach((g, idx) => {
                if (list) {
                    const item = document.createElement('div');
                    item.style.display = 'flex';
                    item.style.justifyContent = 'space-between';
                    item.style.alignItems = 'center';
                    item.style.background = 'var(--surface-hover)';
                    item.style.padding = '0.4rem 0.6rem';
                    item.style.borderRadius = '6px';
                    item.style.border = '1px solid var(--border-color)';
                    item.style.fontSize = '0.85rem';
                    
                    const textSpan = document.createElement('span');
                    textSpan.style.fontWeight = '500';
                    textSpan.style.color = 'var(--text-primary)';
                    textSpan.title = g.models.join(', ');
                    textSpan.textContent = `${g.name} (${g.models.length}개)`;
                    
                    const actionContainer = document.createElement('div');
                    actionContainer.style.display = 'flex';
                    actionContainer.style.gap = '0.5rem';
                    
                    const editBtn = document.createElement('span');
                    editBtn.style.cursor = 'pointer';
                    editBtn.style.color = 'var(--accent-color)';
                    editBtn.style.fontWeight = 'bold';
                    editBtn.style.fontSize = '0.8rem';
                    editBtn.textContent = '수정';
                    editBtn.onclick = () => {
                        openEditGroupModal(idx);
                    };
                    
                    const delBtn = document.createElement('span');
                    delBtn.style.cursor = 'pointer';
                    delBtn.style.color = 'var(--danger)';
                    delBtn.style.fontWeight = 'bold';
                    delBtn.style.fontSize = '0.8rem';
                    delBtn.textContent = '삭제';
                    delBtn.onclick = () => {
                        window.pivotCustomGroups.splice(idx, 1);
                        localStorage.setItem('mps_custom_model_groups', JSON.stringify(window.pivotCustomGroups));
                        renderPivotGroupList();
                        updatePivot();
                        if (currentTab === 'summary') {
                            window.lastSummaryKeys = null;
                            window.currentSummaryRows = null;
                            window.lastComparisonKeys = null;
                            window.currentComparisonRows = null;
                            if (window.compareMode) applyComparisonFilters();
                            else renderSummaryTable();
                        }
                    };
                    
                    actionContainer.appendChild(editBtn);
                    actionContainer.appendChild(delBtn);
                    
                    item.appendChild(textSpan);
                    item.appendChild(actionContainer);
                    list.appendChild(item);
                }

                if (summaryList) {
                    const chip = document.createElement('div');
                    chip.style.display = 'inline-flex';
                    chip.style.alignItems = 'center';
                    chip.style.gap = '0.4rem';
                    chip.style.background = 'var(--surface-hover)';
                    chip.style.padding = '0.25rem 0.55rem';
                    chip.style.borderRadius = '6px';
                    chip.style.border = '1px solid var(--border-color)';
                    chip.style.fontSize = '0.78rem';

                    const chipLabel = document.createElement('span');
                    chipLabel.style.fontWeight = '600';
                    chipLabel.style.color = 'var(--text-primary)';
                    chipLabel.title = g.models.join(', ');
                    chipLabel.textContent = `${g.name} (${g.models.length})`;
                    chipLabel.style.cursor = 'pointer';
                    chipLabel.onclick = () => openEditGroupModal(idx);

                    const chipDel = document.createElement('span');
                    chipDel.style.cursor = 'pointer';
                    chipDel.style.color = 'var(--danger)';
                    chipDel.style.fontWeight = 'bold';
                    chipDel.title = '그룹 삭제';
                    chipDel.textContent = '×';
                    chipDel.onclick = (e) => {
                        e.stopPropagation();
                        window.pivotCustomGroups.splice(idx, 1);
                        localStorage.setItem('mps_custom_model_groups', JSON.stringify(window.pivotCustomGroups));
                        renderPivotGroupList();
                        updatePivot();
                        if (currentTab === 'summary') {
                            window.lastSummaryKeys = null;
                            window.currentSummaryRows = null;
                            window.lastComparisonKeys = null;
                            window.currentComparisonRows = null;
                            if (window.compareMode) applyComparisonFilters();
                            else renderSummaryTable();
                        }
                    };

                    chip.appendChild(chipLabel);
                    chip.appendChild(chipDel);
                    summaryList.appendChild(chip);
                }
            });
        }

        function getUniqueModels() {
            const modelsSet = new Set();
            const addModels = (data) => {
                if (!data) return;
                data.forEach(row => {
                    const m = row.isUnmapped ? (row['UnmappedModel'] || row['Model']) : row.Model;
                    if (m) modelsSet.add(m);
                });
            };
            if (window.compareMode) {
                addModels(window.compareRawA);
                addModels(window.compareRawB);
            } else {
                addModels(rawData);
            }
            return Array.from(modelsSet).sort((a, b) => a.localeCompare(b, 'ko'));
        }

        function openCreateGroupModal() {
            window.editingGroupIndex = null;
            const modal = document.getElementById('pivot-group-modal');
            const titleEl = document.getElementById('pivot-modal-title');
            if (titleEl) titleEl.textContent = '📦 신규 기종 그룹 생성';
            
            const nameInput = document.getElementById('new-group-name');
            nameInput.value = '';
            
            const models = getUniqueModels();
            const container = document.getElementById('group-models-checkboxes');
            container.innerHTML = '';
            
            models.forEach(m => {
                const label = document.createElement('label');
                label.style.display = 'flex';
                label.style.alignItems = 'center';
                label.style.gap = '0.4rem';
                label.style.fontSize = '0.85rem';
                label.style.cursor = 'pointer';
                label.className = 'group-model-item';
                
                const cb = document.createElement('input');
                cb.type = 'checkbox';
                cb.value = m;
                
                label.appendChild(cb);
                label.appendChild(document.createTextNode(m));
                container.appendChild(label);
            });
            
            // Clear search
            document.getElementById('group-model-search').value = '';
            filterGroupModels();
            
            modal.style.display = 'flex';
        }

        function openEditGroupModal(idx) {
            window.editingGroupIndex = idx;
            const group = window.pivotCustomGroups[idx];
            const modal = document.getElementById('pivot-group-modal');
            const titleEl = document.getElementById('pivot-modal-title');
            if (titleEl) titleEl.textContent = '📦 기종 그룹 수정';
            
            const nameInput = document.getElementById('new-group-name');
            nameInput.value = group.name;
            
            const models = getUniqueModels();
            const container = document.getElementById('group-models-checkboxes');
            container.innerHTML = '';
            
            models.forEach(m => {
                const label = document.createElement('label');
                label.style.display = 'flex';
                label.style.alignItems = 'center';
                label.style.gap = '0.4rem';
                label.style.fontSize = '0.85rem';
                label.style.cursor = 'pointer';
                label.className = 'group-model-item';
                
                const cb = document.createElement('input');
                cb.type = 'checkbox';
                cb.value = m;
                if (group.models.includes(m)) {
                    cb.checked = true;
                }
                
                label.appendChild(cb);
                label.appendChild(document.createTextNode(m));
                container.appendChild(label);
            });
            
            // Clear search
            document.getElementById('group-model-search').value = '';
            filterGroupModels();
            
            modal.style.display = 'flex';
        }

        function toggleVisibleModels(checked) {
            const items = document.querySelectorAll('.group-model-item');
            items.forEach(item => {
                if (item.style.display !== 'none') {
                    const cb = item.querySelector('input[type="checkbox"]');
                    if (cb) cb.checked = checked;
                }
            });
        }

        function filterGroupModels() {
            const query = document.getElementById('group-model-search').value.toLowerCase();
            const items = document.querySelectorAll('.group-model-item');
            items.forEach(item => {
                const text = item.textContent.toLowerCase();
                item.style.display = text.includes(query) ? 'flex' : 'none';
            });
        }

        function closeCreateGroupModal() {
            document.getElementById('pivot-group-modal').style.display = 'none';
        }

        function saveCustomGroup() {
            const nameInput = document.getElementById('new-group-name');
            const name = nameInput.value.trim();
            if (!name) {
                alert('그룹명을 입력하세요.');
                return;
            }
            
            const checkboxes = document.querySelectorAll('#group-models-checkboxes input[type="checkbox"]:checked');
            const selectedModels = Array.from(checkboxes).map(cb => cb.value);
            
            if (selectedModels.length === 0) {
                alert('최소 한 개 이상의 기종을 선택하세요.');
                return;
            }
            
            if (window.editingGroupIndex !== null && window.editingGroupIndex !== undefined) {
                window.pivotCustomGroups[window.editingGroupIndex] = {
                    name: name,
                    models: selectedModels
                };
            } else {
                window.pivotCustomGroups.push({
                    name: name,
                    models: selectedModels
                });
            }
            localStorage.setItem('mps_custom_model_groups', JSON.stringify(window.pivotCustomGroups));
            
            closeCreateGroupModal();
            renderPivotGroupList();
            updatePivot();
            if (currentTab === 'summary') {
                window.lastSummaryKeys = null;
                window.currentSummaryRows = null;
                window.lastComparisonKeys = null;
                window.currentComparisonRows = null;
                if (window.compareMode) applyComparisonFilters();
                else renderSummaryTable();
            }
        }

        function getFilteredPivotData(data) {
            if (!data) return [];
            const searchVal = searchModel.value.toLowerCase();
            const unmappedOnly = checkUnmapped.checked;
            
            return data.filter(row => {
                if (unmappedOnly && !row.isUnmapped) return false;

                const matchSite = isSiteMatch(row['Site'], activeFilters.selectedSites, activeFilters.sites);
                const matchGroup = activeFilters.selectedGroups.includes(row['Group'] || '') || (!row['Group'] && activeFilters.selectedGroups.length === activeFilters.groups.length);
                const matchMonth = activeFilters.selectedMonths.includes(row['Month'] || '') || (!row['Month'] && activeFilters.selectedMonths.length === activeFilters.months.length);
                const division = getDivision(row['Group']);
                const matchDivision = activeFilters.selectedDivisions.includes(division);
                
                const shift = getShift(row);
                const isNamsan = isNamsanSite(row['Site'], row.LineName);
                const isAllShiftsSelected = activeFilters.selectedShifts.length === activeFilters.shifts.length;
                const matchShift = !isNamsan || isAllShiftsSelected || activeFilters.selectedShifts.includes(shift);

                const rowModel = row['Model'] || row['UnmappedModel'] || '';
                const matchModel = activeFilters.selectedModels.includes(rowModel) || (!rowModel && activeFilters.selectedModels.length === activeFilters.models.length);

                const model = (row['Model'] || row['UnmappedModel'] || '').toLowerCase();
                const product = (row['Product'] || row['ProductName'] || '').toLowerCase();
                const code = (row['Code'] || row['ModelCode'] || '').toLowerCase();

                const matchSearch = !searchVal || 
                                   model.includes(searchVal) ||
                                   product.includes(searchVal) ||
                                   code.includes(searchVal);
                
                return matchSite && matchGroup && matchMonth && matchDivision && matchShift && matchModel && matchSearch;
            });
        }

        function getRowKeyData(row, customGroups) {
            const division = getDivision(row.Group) || '기타';
            const group = row.Group || '-';
            const model = row.isUnmapped ? (row['UnmappedModel'] || row['Model'] || '-') : (row.Model || '-');
            const site = row.Site || '-';
            const month = row.Month || '-';
            
            let modelGroup = model;
            for (const g of customGroups) {
                if (g.models.includes(model)) {
                    modelGroup = g.name;
                    break;
                }
            }
            
            return { division, group, site, model: modelGroup, month, qty: parseInt(row.Qty) || 0 };
        }

        function updatePivot() {
            let sourceData = [];
            if (window.compareMode) {
                const sourceVal = document.getElementById('pivot-data-source').value;
                const rawDataToUse = sourceVal === 'A' ? (window.compareRawA || []) : (window.compareRawB || []);
                sourceData = getFilteredPivotData(rawDataToUse);
                document.getElementById('pivot-source-section').style.display = 'flex';
            } else {
                sourceData = filteredData;
                document.getElementById('pivot-source-section').style.display = 'none';
            }
            
            const titleEl = document.getElementById('pivot-table-title');
            if (titleEl) {
                if (window.compareMode) {
                    const sourceVal = document.getElementById('pivot-data-source').value;
                    const fileName = sourceVal === 'A' ? (document.getElementById('compare-file-a') ? document.getElementById('compare-file-a').value : '파일 A') : (document.getElementById('compare-file-b') ? document.getElementById('compare-file-b').value : '파일 B');
                    titleEl.textContent = `📊 피벗테이블 - ${fileName}`;
                } else {
                    titleEl.textContent = `📊 피벗테이블 - 현재 계획 데이터`;
                }
            }
            
            const rowGroupChecked = document.getElementById('pivot-row-group').checked;
            const rowSiteChecked = document.getElementById('pivot-row-site').checked;
            const rowModelChecked = document.getElementById('pivot-row-model').checked;
            const colMonthChecked = document.getElementById('pivot-col-month').checked;
            
            const activeRowDims = [];
            if (rowGroupChecked) activeRowDims.push({ key: 'group', label: '기종분류' });
            if (rowSiteChecked) activeRowDims.push({ key: 'site', label: '생산처' });
            if (rowModelChecked) activeRowDims.push({ key: 'model', label: '기종/그룹' });
            
            const monthsSet = new Set();
            if (colMonthChecked) {
                sourceData.forEach(row => {
                    if (row.Month) monthsSet.add(row.Month);
                });
            }
            const sortedMonths = sortMonthsChronologically(Array.from(monthsSet));
            
            const pivotCache = {};
            sourceData.forEach(row => {
                const data = getRowKeyData(row, window.pivotCustomGroups);
                const keyParts = activeRowDims.map(d => data[d.key]);
                const keyStr = keyParts.join('||') || '전체';
                
                if (!pivotCache[keyStr]) {
                    pivotCache[keyStr] = {
                        dims: {},
                        monthlyData: {}
                    };
                    activeRowDims.forEach(d => {
                        pivotCache[keyStr].dims[d.key] = data[d.key];
                    });
                }
                
                const mKey = colMonthChecked ? data.month : '합계';
                if (!pivotCache[keyStr].monthlyData[mKey]) {
                    pivotCache[keyStr].monthlyData[mKey] = 0;
                }
                pivotCache[keyStr].monthlyData[mKey] += data.qty;
            });
            
            let pivotRows = Object.values(pivotCache);
            
            pivotRows.sort((a, b) => {
                for (const d of activeRowDims) {
                    const valA = a.dims[d.key] || '';
                    const valB = b.dims[d.key] || '';
                    const comp = valA.localeCompare(valB, 'ko');
                    if (comp !== 0) return comp;
                }
                return 0;
            });

            // Keep custom sorting if pivot row keys are the same, while always applying fresh monthlyData
            const currentKeys = pivotRows.map(rowItem => {
                return activeRowDims.map(d => rowItem.dims[d.key]).join('||');
            }).join('##');

            if (window.lastPivotKeys === currentKeys && window.currentPivotRows) {
                pivotRows = window.currentPivotRows.map(oldRow => {
                    const k = activeRowDims.map(d => oldRow.dims[d.key]).join('||') || '전체';
                    return pivotCache[k] || oldRow;
                });
                window.currentPivotRows = pivotRows;
            } else {
                window.currentPivotRows = pivotRows;
                window.lastPivotKeys = currentKeys;
            }
            
            // Spans calculation
            for (let dIndex = 0; dIndex < activeRowDims.length; dIndex++) {
                const dimKey = activeRowDims[dIndex].key;
                let i = 0;
                while (i < pivotRows.length) {
                    let j = i;
                    while (j < pivotRows.length) {
                        let match = true;
                        for (let k = 0; k <= dIndex; k++) {
                            const dk = activeRowDims[k].key;
                            if (pivotRows[j].dims[dk] !== pivotRows[i].dims[dk]) {
                                match = false;
                                break;
                            }
                        }
                        if (!match) break;
                        j++;
                    }
                    const span = j - i;
                    if (!pivotRows[i].spans) pivotRows[i].spans = {};
                    pivotRows[i].spans[dimKey] = span;
                    for (let m = i + 1; m < j; m++) {
                        if (!pivotRows[m].spans) pivotRows[m].spans = {};
                        pivotRows[m].spans[dimKey] = 0;
                    }
                    i = j;
                }
            }
            
            const thead = document.getElementById('pivot-head');
            thead.innerHTML = '';
            const trHead = document.createElement('tr');
            
            // Move header
            const thMove = document.createElement('th');
            thMove.textContent = '순서';
            thMove.style.textAlign = 'center';
            thMove.style.width = '60px';
            trHead.appendChild(thMove);
            
            if (activeRowDims.length === 0) {
                const th = document.createElement('th');
                th.textContent = '구분';
                th.style.textAlign = 'center';
                trHead.appendChild(th);
            } else {
                activeRowDims.forEach(d => {
                    const th = document.createElement('th');
                    th.textContent = d.label;
                    th.style.textAlign = 'center';
                    trHead.appendChild(th);
                });
            }
            
            if (colMonthChecked) {
                sortedMonths.forEach(m => {
                    const th = document.createElement('th');
                    th.textContent = m;
                    th.style.textAlign = 'center';
                    trHead.appendChild(th);
                });
            }
            
            const thTotal = document.createElement('th');
            thTotal.textContent = '합계';
            thTotal.style.textAlign = 'center';
            trHead.appendChild(thTotal);

            const thAvg = document.createElement('th');
            thAvg.textContent = '월평균';
            thAvg.style.textAlign = 'center';
            trHead.appendChild(thAvg);

            thead.appendChild(trHead);
            
            const tbody = document.getElementById('pivot-body');
            tbody.innerHTML = '';
            
            const monthTotals = {};
            sortedMonths.forEach(m => { monthTotals[m] = 0; });
            let grandTotal = 0;
            const allMonthsInSource = new Set();
            sourceData.forEach(r => { if (r.Month) allMonthsInSource.add(r.Month); });
            const pivotMonthCount = colMonthChecked ? sortedMonths.length : allMonthsInSource.size;
            
            if (pivotRows.length === 0) {
                const trEmpty = document.createElement('tr');
                const tdEmpty = document.createElement('td');
                tdEmpty.colSpan = (activeRowDims.length || 1) + sortedMonths.length + 3;
                tdEmpty.textContent = '조건에 일치하는 데이터가 없습니다.';
                tdEmpty.style.textAlign = 'center';
                tdEmpty.style.padding = '2rem';
                tdEmpty.style.color = 'var(--text-secondary)';
                trEmpty.appendChild(tdEmpty);
                tbody.appendChild(trEmpty);
                return;
            }
            
            pivotRows.forEach((rowItem, idx) => {
                const tr = document.createElement('tr');

                // Move button cell
                const tdSort = document.createElement('td');
                tdSort.style.textAlign = 'center';
                tdSort.style.verticalAlign = 'middle';
                
                const btnContainer = document.createElement('div');
                btnContainer.style.display = 'flex';
                btnContainer.style.gap = '4px';
                btnContainer.style.justifyContent = 'center';
                
                const btnUp = document.createElement('button');
                btnUp.className = 'row-move-btn';
                btnUp.textContent = '▲';
                btnUp.title = '위로 이동';
                btnUp.onclick = (e) => {
                    e.stopPropagation();
                    moveRow(idx, -1, 'pivot');
                };
                
                const btnDown = document.createElement('button');
                btnDown.className = 'row-move-btn';
                btnDown.textContent = '▼';
                btnDown.title = '아래로 이동';
                btnDown.onclick = (e) => {
                    e.stopPropagation();
                    moveRow(idx, 1, 'pivot');
                };
                
                btnContainer.appendChild(btnUp);
                btnContainer.appendChild(btnDown);
                tdSort.appendChild(btnContainer);
                tr.appendChild(tdSort);
                
                if (activeRowDims.length === 0) {
                    const td = document.createElement('td');
                    td.textContent = '전체';
                    td.style.textAlign = 'center';
                    tr.appendChild(td);
                } else {
                    activeRowDims.forEach(d => {
                        const span = rowItem.spans[d.key];
                        if (span === 0) return;
                        const td = document.createElement('td');
                        td.textContent = rowItem.dims[d.key] || '-';
                        td.style.textAlign = 'center';
                        td.rowSpan = span;
                        td.style.verticalAlign = 'middle';
                        tr.appendChild(td);
                    });
                }
                
                let rowSum = 0;
                if (colMonthChecked) {
                    sortedMonths.forEach(m => {
                        const val = rowItem.monthlyData[m] || 0;
                        rowSum += val;
                        monthTotals[m] += val;
                        
                        const td = document.createElement('td');
                        td.textContent = val > 0 ? val.toLocaleString() : '-';
                        td.style.textAlign = 'center';
                        tr.appendChild(td);
                    });
                } else {
                    rowSum = rowItem.monthlyData['합계'] || 0;
                }
                
                grandTotal += rowSum;
                
                const tdTotal = document.createElement('td');
                tdTotal.textContent = rowSum > 0 ? rowSum.toLocaleString() : '-';
                tdTotal.style.textAlign = 'center';
                tdTotal.style.fontWeight = 'bold';
                tr.appendChild(tdTotal);

                const tdAvg = document.createElement('td');
                const rowAvg = pivotMonthCount > 0 ? (rowSum / pivotMonthCount) : 0;
                tdAvg.textContent = (rowSum > 0 && pivotMonthCount > 0) ? rowAvg.toFixed(1) : '-';
                tdAvg.style.textAlign = 'center';
                tdAvg.style.fontWeight = 'bold';
                tdAvg.style.color = 'var(--accent-color)';
                tr.appendChild(tdAvg);
                
                tbody.appendChild(tr);
            });
            
            const trGrand = document.createElement('tr');
            trGrand.style.fontWeight = 'bold';
            trGrand.style.background = 'rgba(59, 130, 246, 0.08)';
            
            const tdLabel = document.createElement('td');
            tdLabel.colSpan = (activeRowDims.length || 1) + 1;
            tdLabel.textContent = '총합계';
            tdLabel.style.textAlign = 'center';
            trGrand.appendChild(tdLabel);
            
            if (colMonthChecked) {
                sortedMonths.forEach(m => {
                    const val = monthTotals[m];
                    const td = document.createElement('td');
                    td.textContent = val > 0 ? val.toLocaleString() : '-';
                    td.style.textAlign = 'center';
                    trGrand.appendChild(td);
                });
            }
            
            const tdGrandTotal = document.createElement('td');
            tdGrandTotal.textContent = grandTotal > 0 ? grandTotal.toLocaleString() : '-';
            tdGrandTotal.style.textAlign = 'center';
            trGrand.appendChild(tdGrandTotal);

            const tdGrandAvg = document.createElement('td');
            const grandAvg = pivotMonthCount > 0 ? (grandTotal / pivotMonthCount) : 0;
            tdGrandAvg.textContent = (grandTotal > 0 && pivotMonthCount > 0) ? grandAvg.toFixed(1) : '-';
            tdGrandAvg.style.textAlign = 'center';
            tdGrandAvg.style.color = 'var(--accent-color)';
            trGrand.appendChild(tdGrandAvg);
            
            tbody.appendChild(trGrand);
        }

        // ========== SAP Component Requirement (BOM) & Pilot Production Logic ==========

        function getMonthOrder(monthStr) {
            if (!monthStr) return 999;
            const num = parseInt(monthStr.replace(/[^0-9]/g, ''));
            return num || 999;
        }

        function isInitialProduction(model, month) {
            if (!model || !month) return false;
            if (!window.masterPlanPool || window.masterPlanPool.length === 0) return false;
            
            const targetMonthOrder = getMonthOrder(month);
            const modelKey = getMatchKey(model);
            
            // Check if there are any plans for the same model in prior months
            const hasPriorPlan = window.masterPlanPool.some(p => {
                if (getMatchKey(p.Model) !== modelKey) return false;
                return getMonthOrder(p.Month) < targetMonthOrder;
            });
            
            return !hasPriorPlan;
        }

        function getModelForComponent(compRow) {
            if (!compRow) return '';
            
            // 1. Try matching by Serial No
            if (compRow.Serial && compRow.Serial !== '-') {
                const match = rawData.find(r => r.Serial === compRow.Serial);
                if (match) return match.Model;
            }
            // 2. Try matching by Sales Doc
            if (compRow.SalesDoc && compRow.SalesDoc !== '-') {
                const match = rawData.find(r => r.SalesDoc === compRow.SalesDoc);
                if (match) return match.Model;
            }
            // 3. Fallback to extracting from ParentMat
            if (compRow.ParentMat) {
                return getMatchKey(compRow.ParentMat);
            }
            return '';
        }

        function isInitialComponent(componentCode, monthStr) {
            if (!componentCode || !monthStr) return false;
            const targetOrder = getMonthOrder(monthStr);
            const minOrder = compMinMonthOrder[componentCode];
            if (minOrder === undefined) return true;
            return minOrder >= targetOrder;
        }

        function toggleCompMaterialDropdown(e) {
            e.stopPropagation();
            const dropdown = document.getElementById('comp-material-dropdown');
            if (dropdown) {
                const opening = dropdown.style.display === 'none';
                dropdown.style.display = opening ? 'block' : 'none';
                if (opening) {
                    const search = document.getElementById('comp-material-search');
                    if (search) setTimeout(() => search.focus(), 0);
                }
            }
        }

        // 품명 필터 목록 검색: 품번/품명에 입력한 단어가 모두 포함된 항목만 표시
        function getCompMaterialSearchTokens() {
            const v = (document.getElementById('comp-material-search')?.value || '').trim().toLowerCase();
            return v ? v.split(/\s+/).filter(Boolean) : [];
        }

        function filterCompMaterialList() {
            const tokens = getCompMaterialSearchTokens();
            const labels = document.querySelectorAll('#comp-material-list label');
            let shown = 0;
            labels.forEach(label => {
                const hay = label.dataset.search || '';
                const visible = tokens.length === 0 || tokens.every(t => hay.includes(t));
                label.style.display = visible ? 'flex' : 'none';
                if (visible) shown++;
            });
            const countEl = document.getElementById('comp-material-count');
            if (countEl) {
                const sel = selectedCompMaterials.length ? ` · 선택 ${selectedCompMaterials.length}` : '';
                countEl.textContent = tokens.length ? `검색 ${shown} / ${labels.length}개${sel}` : `${labels.length}개${sel}`;
            }
            const allBtn = document.getElementById('comp-material-select-all');
            const clearBtn = document.getElementById('comp-material-clear');
            if (allBtn) allBtn.textContent = tokens.length ? '검색결과 선택' : '전체 선택';
            if (clearBtn) clearBtn.textContent = tokens.length ? '검색결과 해제' : '선택 해제';
        }

        function updateCompMaterialBtnText() {
            const btn = document.getElementById('comp-material-btn');
            if (!btn) return;
            if (selectedCompMaterials.length === 0) {
                btn.innerHTML = '전체보기 <span style="position: absolute; right: 0.8rem; top: 50%; transform: translateY(-50%); pointer-events: none;">▼</span>';
            } else if (selectedCompMaterials.length === 1) {
                btn.innerHTML = `${selectedCompMaterials[0]} <span style="position: absolute; right: 0.8rem; top: 50%; transform: translateY(-50%); pointer-events: none;">▼</span>`;
            } else {
                btn.innerHTML = `선택됨 (${selectedCompMaterials.length}개) <span style="position: absolute; right: 0.8rem; top: 50%; transform: translateY(-50%); pointer-events: none;">▼</span>`;
            }
        }

        function selectAllCompMaterials(selectAll) {
            const searching = getCompMaterialSearchTokens().length > 0;
            const checkboxes = document.querySelectorAll('#comp-material-list input[type="checkbox"]');
            if (!searching) selectedCompMaterials = [];
            checkboxes.forEach(cb => {
                // 검색 중에는 검색 결과(보이는 항목)에만 적용하고, 다른 선택은 유지
                if (searching && cb.closest('label').style.display === 'none') return;
                cb.checked = selectAll;
                if (selectAll) {
                    if (!selectedCompMaterials.includes(cb.value)) selectedCompMaterials.push(cb.value);
                } else if (searching) {
                    selectedCompMaterials = selectedCompMaterials.filter(x => x !== cb.value);
                }
            });
            updateCompMaterialBtnText();
            filterCompMaterialList();
            runWithLoading(() => renderComponentTable(), '가공품 필터 적용 중...');
        }

        function rebuildComponentMaterialDropdown() {
            const listContainer = document.getElementById('comp-material-list');
            if (!listContainer) return;
            
            const searchVal = searchModel.value.toLowerCase().trim();
            const showSqOnly = document.getElementById('filter-comp-sq')?.checked;
            const showNoHistoryOnly = document.getElementById('filter-comp-no-history')?.checked;
            const showUnitAOnly = document.getElementById('filter-comp-unit-a')?.checked;
            const showAllPurchased = document.getElementById('filter-comp-all')?.checked;
            
            // Gather components from filteredData
            const uniqueMap = new Map();
            filteredData.forEach(r => {
                if (r.isUnmapped) return;
                let matched = [];
                if (r.Serial && r.Serial !== '-') {
                    matched = compBySerial[r.Serial] || [];
                }
                if (matched.length === 0 && r.SalesDoc && r.SalesDoc !== '-') {
                    matched = compBySalesDoc[r.SalesDoc] || [];
                }
                
                const model = r.Model || '';
                const modelLower = searchVal ? (r._modelLower !== undefined ? r._modelLower : (r._modelLower = model.toLowerCase())) : '';
                for (let i = 0, len = matched.length; i < len; i++) {
                    const c = matched[i];
                    const isSq = c._isSq !== undefined ? c._isSq : !!(c.SortString && (c.SortString === 'SQ' || c.SortString.includes('SQ')));
                    const isNoHistory = c._isNoHistory !== undefined ? c._isNoHistory : isInitialComponent(c.Component, c.Month);
                    
                    // Apply other local filters (except selectedCompMaterials)
                    if (showSqOnly && !isSq) continue;
                    if (showNoHistoryOnly && !isNoHistory) continue;
                    if (showUnitAOnly) {
                        if (!c.IsUnitA) continue;
                    } else if (!showAllPurchased) {
                        if (!c.IsInhouse) continue;
                    }
                    
                    if (searchVal) {
                        const compLower = c._compLower || '';
                        const descLower = c._descLower || '';
                        const parentLower = c._parentLower || '';
                        
                        const matchSearch = modelLower.includes(searchVal) ||
                                           compLower.includes(searchVal) ||
                                           descLower.includes(searchVal) ||
                                           parentLower.includes(searchVal) ||
                                           `${c.Serial || ''} ${c.SalesDoc || ''} ${c.Order || ''}`.toLowerCase().includes(searchVal);
                        if (!matchSearch) continue;
                    }
                    
                    if (c.Component && !uniqueMap.has(c.Component)) {
                        uniqueMap.set(c.Component, c.CompDesc || '');
                    }
                }
            });
            
            // Filter selectedCompMaterials to only keep ones that are still in uniqueMap
            selectedCompMaterials = selectedCompMaterials.filter(code => uniqueMap.has(code));
            
            const sortedKeys = Array.from(uniqueMap.keys()).sort();
            listContainer.innerHTML = '';
            
            const listFrag = document.createDocumentFragment();
            sortedKeys.forEach(comp => {
                const desc = uniqueMap.get(comp);
                const isChecked = selectedCompMaterials.includes(comp);
                
                const label = document.createElement('label');
                label.style.display = 'flex';
                label.style.alignItems = 'center';
                label.style.gap = '0.5rem';
                label.style.padding = '0.25rem 0.5rem';
                label.style.borderRadius = '4px';
                label.style.cursor = 'pointer';
                label.style.fontSize = '0.85rem';
                label.style.color = 'var(--text-primary)';
                label.dataset.search = `${comp} ${desc}`.toLowerCase();

                label.onmouseover = () => { label.style.backgroundColor = 'var(--surface-hover)'; };
                label.onmouseout = () => { label.style.backgroundColor = 'transparent'; };
                
                const cb = document.createElement('input');
                cb.type = 'checkbox';
                cb.value = comp;
                cb.checked = isChecked;
                cb.style.width = '14px';
                cb.style.height = '14px';
                cb.style.cursor = 'pointer';
                
                cb.onchange = (e) => {
                    if (e.target.checked) {
                        if (!selectedCompMaterials.includes(comp)) {
                            selectedCompMaterials.push(comp);
                        }
                    } else {
                        selectedCompMaterials = selectedCompMaterials.filter(x => x !== comp);
                    }
                    updateCompMaterialBtnText();
                    filterCompMaterialList();
                    runWithLoading(() => renderComponentTable(), '가공품 필터 적용 중...');
                };

                label.appendChild(cb);
                
                const textSpan = document.createElement('span');
                textSpan.textContent = `${comp} (${desc})`;
                label.appendChild(textSpan);
                
                listFrag.appendChild(label);
            });
            listContainer.appendChild(listFrag);

            updateCompMaterialBtnText();
            filterCompMaterialList(); // 다른 필터로 목록이 다시 만들어져도 검색어 유지
        }

        function filterComponentData() {
            const searchVal = searchModel.value.toLowerCase().trim();
            const showSqOnly = document.getElementById('filter-comp-sq')?.checked;
            const showNoHistoryOnly = document.getElementById('filter-comp-no-history')?.checked;
            const showUnitAOnly = document.getElementById('filter-comp-unit-a')?.checked;
            const showAllPurchased = document.getElementById('filter-comp-all')?.checked;
            const selectedCompSet = new Set(selectedCompMaterials);
            const filteredComps = [];
            filteredData.forEach(r => {
                if (r.isUnmapped) return; // Skip unmapped rows to avoid incorrect components
                
                let matched = [];
                if (r.Serial && r.Serial !== '-') {
                    matched = compBySerial[r.Serial] || [];
                }
                if (matched.length === 0 && r.SalesDoc && r.SalesDoc !== '-') {
                    matched = compBySalesDoc[r.SalesDoc] || [];
                }
                
                const model = r.Model || '';
                const modelLower = searchVal ? (r._modelLower !== undefined ? r._modelLower : (r._modelLower = model.toLowerCase())) : '';
                for (let i = 0, len = matched.length; i < len; i++) {
                    const c = matched[i];
                    const isSq = c._isSq !== undefined ? c._isSq : !!(c.SortString && (c.SortString === 'SQ' || c.SortString.includes('SQ')));
                    const isNoHistory = c._isNoHistory !== undefined ? c._isNoHistory : isInitialComponent(c.Component, c.Month);
                    
                    // Apply local filters
                    if (showSqOnly && !isSq) continue;
                    if (showNoHistoryOnly && !isNoHistory) continue;
                    if (showUnitAOnly) {
                        if (!c.IsUnitA) continue;
                    } else if (!showAllPurchased) {
                        if (!c.IsInhouse) continue;
                    }
                    if (selectedCompSet.size > 0 && !selectedCompSet.has(c.Component)) continue;
                    
                    if (searchVal) {
                        const compLower = c._compLower || '';
                        const descLower = c._descLower || '';
                        const parentLower = c._parentLower || '';
                        
                        const matchSearch = modelLower.includes(searchVal) ||
                                           compLower.includes(searchVal) ||
                                           descLower.includes(searchVal) ||
                                           parentLower.includes(searchVal) ||
                                           `${c.Serial || ''} ${c.SalesDoc || ''} ${c.Order || ''}`.toLowerCase().includes(searchVal);
                        if (!matchSearch) continue;
                    }
                    
                    filteredComps.push({
                        Month: c.Month,
                        SalesDoc: c.SalesDoc,
                        Serial: c.Serial,
                        Order: c.Order,
                        Component: c.Component,
                        CompDesc: c.CompDesc,
                        Qty: c.Qty,
                        ParentMat: c.ParentMat,
                        DirectParent: c.DirectParent || '',
                        ProdYm: c.ProdYm || 0,
                        ReqDate: c.ReqDate,
                        SortString: c.SortString,
                        WareCtrl: c.WareCtrl,
                        WareCtrlDesc: c.WareCtrlDesc,
                        IsUnitA: c.IsUnitA,
                        Plant: c.Plant,
                        ProcType: c.ProcType,
                        SpecProc: c.SpecProc,
                        IsInhouse: c.IsInhouse,
                        Model: model,
                        IsSq: isSq,
                        IsNoHistory: isNoHistory,
                        ParentRow: r
                    });
                }
            });

            window._lastRawCompCount = filteredComps.length;
            const dedupByComp = document.getElementById('filter-comp-dedup')?.checked;
            if (dedupByComp && filteredComps.length > 0) {
                const dedupMap = new Map();
                for (let i = 0; i < filteredComps.length; i++) {
                    const item = filteredComps[i];
                    const key = (item.Component || '').trim().toUpperCase();
                    if (!dedupMap.has(key)) {
                        dedupMap.set(key, {
                            ...item,
                            _serialSet: new Set(item.Serial && item.Serial !== '-' ? [item.Serial] : []),
                            _salesDocSet: new Set(item.SalesDoc && item.SalesDoc !== '-' ? [item.SalesDoc] : []),
                            _parentMatSet: new Set(item.ParentMat && item.ParentMat !== '-' ? [item.ParentMat] : []),
                            _modelSet: new Set(item.Model && item.Model !== '-' ? [item.Model] : []),
                            _mergedCount: 1
                        });
                    } else {
                        const existing = dedupMap.get(key);
                        existing.Qty += (item.Qty || 0);
                        existing._mergedCount++;
                        if (item.Serial && item.Serial !== '-') existing._serialSet.add(item.Serial);
                        if (item.SalesDoc && item.SalesDoc !== '-') existing._salesDocSet.add(item.SalesDoc);
                        if (item.ParentMat && item.ParentMat !== '-') existing._parentMatSet.add(item.ParentMat);
                        if (item.Model && item.Model !== '-') existing._modelSet.add(item.Model);
                        if (item.IsSq) existing.IsSq = true;
                        if (item.IsNoHistory) existing.IsNoHistory = true;
                    }
                }
                const dedupList = [];
                for (const entry of dedupMap.values()) {
                    if (entry._serialSet.size > 1) {
                        const firstSerial = Array.from(entry._serialSet)[0];
                        entry.Serial = `${firstSerial} 외 ${entry._serialSet.size - 1}대`;
                    }
                    if (entry._salesDocSet.size > 1) {
                        const firstSo = Array.from(entry._salesDocSet)[0];
                        entry.SalesDoc = `${firstSo} 외 ${entry._salesDocSet.size - 1}건`;
                    }
                    if (entry._parentMatSet.size > 1) {
                        const firstPm = Array.from(entry._parentMatSet)[0];
                        entry.ParentMat = `${firstPm} 외 ${entry._parentMatSet.size - 1}종`;
                    }
                    if (entry._modelSet.size > 1) {
                        const firstMd = Array.from(entry._modelSet)[0];
                        entry.Model = `${firstMd} 외 ${entry._modelSet.size - 1}종`;
                    }
                    dedupList.push(entry);
                }
                return dedupList;
            }

            return filteredComps;
        }

        function renderComponentTable() {
            const table = document.getElementById('component-table');
            const tbody = document.getElementById('component-body');
            const tfoot = document.getElementById('component-foot');
            if (!tbody || !table) return;
            
            const filteredComps = filterComponentData();
            const isDedup = document.getElementById('filter-comp-dedup')?.checked;
            const rawCount = window._lastRawCompCount || filteredComps.length;
            
            const subEl = document.getElementById('component-count-sub');
            if (subEl) {
                const showUnitAOnly = document.getElementById('filter-comp-unit-a')?.checked;
                const showAllPurchased = document.getElementById('filter-comp-all')?.checked;
                let modeText = '🔩 사내 가공품(E)만 표시 중';
                if (showUnitAOnly) modeText = '⭐ A급 유니트(PS/PZ)만 표시 중';
                else if (showAllPurchased) modeText = '📋 전체 부품(F 구매품 포함) 표시 중';

                const dedupInfo = isDedup ? ` <span style="color: var(--accent-color); font-weight: 700;">(품번 중복 제거 적용 · 원본 ${rawCount.toLocaleString()}건)</span>` : '';

                if (filteredComps.length > 2000) {
                    subEl.innerHTML = `검색 결과: <b>${filteredComps.length.toLocaleString()}</b>건${dedupInfo} <span style="font-size:0.82rem; margin-left:0.5rem; color:var(--text-secondary); font-weight:600;">[${modeText}]</span> (상위 2,000건만 표시 중, 전체 데이터는 엑셀 내보내기를 이용해 주세요)`;
                    subEl.style.color = 'var(--warning)';
                } else {
                    subEl.innerHTML = `검색 결과: <b>${filteredComps.length.toLocaleString()}</b>건${dedupInfo} <span style="font-size:0.82rem; margin-left:0.5rem; color:var(--text-secondary); font-weight:600;">[${modeText}]</span>`;
                    subEl.style.color = 'var(--text-secondary)';
                }
            }

            // Render Header dynamically with click-to-sort indicators
            const thead = table.querySelector('thead');
            if (thead) {
                thead.innerHTML = '';
                const trHead = document.createElement('tr');
                const thSeq = document.createElement('th');
                thSeq.style.width = '60px';
                thSeq.style.textAlign = 'center';
                thSeq.textContent = '순서';
                trHead.appendChild(thSeq);

                compUserVisibleHeaders.forEach(h => {
                    const th = document.createElement('th');
                    th.style.cursor = 'pointer';
                    th.style.userSelect = 'none';
                    if (h === 'Qty') th.style.textAlign = 'right';
                    else if (h === 'Category') th.style.textAlign = 'center';

                    let label = compHeaderLabels[h] || h;
                    if (compSortKey === h) {
                        label += compSortDirection === 'asc' ? ' ▲' : ' ▼';
                        th.style.color = '#3b82f6';
                    } else {
                        label += ' ↕';
                    }
                    th.textContent = label;

                    th.onclick = () => {
                        if (compSortKey === h) {
                            compSortDirection = compSortDirection === 'asc' ? 'desc' : 'asc';
                        } else {
                            compSortKey = h;
                            compSortDirection = 'asc';
                        }
                        runWithLoading(() => renderComponentTable(), '가공품 정렬 중...');
                    };
                    trHead.appendChild(th);
                });
                thead.appendChild(trHead);
            }
            
            tbody.innerHTML = '';
            
            if (filteredComps.length === 0) {
                const totalCols = compUserVisibleHeaders.length + 1;
                tbody.innerHTML = `<tr><td colspan="${totalCols}" style="text-align: center; color: var(--text-secondary); padding: 2rem;">필터링된 결과가 없습니다.</td></tr>`;
                if (tfoot) tfoot.style.display = 'none';
                return;
            }
            if (tfoot) tfoot.style.display = '';

            // Apply Sorting if sortKey is set
            if (compSortKey && compSortDirection) {
                filteredComps.sort((a, b) => {
                    let valA = a[compSortKey];
                    let valB = b[compSortKey];
                    if (compSortKey === 'Category') {
                        valA = a.IsSq ? '1_SQ' : (a.IsNoHistory ? '2_NoHistory' : '3_Mass');
                        valB = b.IsSq ? '1_SQ' : (b.IsNoHistory ? '2_NoHistory' : '3_Mass');
                    } else if (compSortKey === 'Month') {
                        valA = a.ProdYm || getMonthOrder(a.Month);
                        valB = b.ProdYm || getMonthOrder(b.Month);
                    }
                    if (typeof valA === 'number' && typeof valB === 'number') {
                        return compSortDirection === 'asc' ? valA - valB : valB - valA;
                    }
                    valA = (valA || '').toString().toUpperCase();
                    valB = (valB || '').toString().toUpperCase();
                    if (valA < valB) return compSortDirection === 'asc' ? -1 : 1;
                    if (valA > valB) return compSortDirection === 'asc' ? 1 : -1;
                    return 0;
                });
            }

            // Calculate total quantity sum
            let totalQty = 0;
            filteredComps.forEach(c => {
                totalQty += c.Qty;
            });

            // Update Footer colspan & total Qty
            if (tfoot) {
                tfoot.innerHTML = '';
                const trFoot = document.createElement('tr');
                trFoot.style.fontWeight = 'bold';
                trFoot.style.background = 'var(--surface-hover)';
                trFoot.style.borderTop = '2px solid var(--border-color)';

                const qtyIndex = compUserVisibleHeaders.indexOf('Qty');
                let leftColspan = 1;
                if (qtyIndex !== -1) {
                    leftColspan = qtyIndex + 1; // including 순서
                } else {
                    leftColspan = compUserVisibleHeaders.length;
                }

                const tdTitle = document.createElement('td');
                tdTitle.colSpan = leftColspan;
                tdTitle.style.textAlign = 'center';
                tdTitle.style.padding = '0.75rem 1rem';
                tdTitle.style.color = 'var(--text-primary)';
                tdTitle.textContent = '조회된 총 소요량 합계';
                trFoot.appendChild(tdTitle);

                if (qtyIndex !== -1) {
                    const tdQtyVal = document.createElement('td');
                    tdQtyVal.style.textAlign = 'right';
                    tdQtyVal.style.padding = '0.75rem 1rem';
                    tdQtyVal.style.fontWeight = '800';
                    tdQtyVal.style.fontSize = '1rem';
                    tdQtyVal.style.color = 'var(--accent-color)';
                    tdQtyVal.textContent = totalQty.toLocaleString();
                    trFoot.appendChild(tdQtyVal);

                    const rightColspan = compUserVisibleHeaders.length - (qtyIndex + 1);
                    if (rightColspan > 0) {
                        const tdRight = document.createElement('td');
                        tdRight.colSpan = rightColspan;
                        trFoot.appendChild(tdRight);
                    }
                }
                tfoot.appendChild(trFoot);
            }
            
            const limit = Math.min(filteredComps.length, 2000);
            const frag = document.createDocumentFragment();
            for (let idx = 0; idx < limit; idx++) {
                const c = filteredComps[idx];
                const tr = document.createElement('tr');
                tr.style.cursor = 'pointer';
                tr.addEventListener('dblclick', () => {
                    if (c.ParentRow) {
                        showItemDetail(c.ParentRow);
                    }
                });
                tr._row = c.ParentRow || null;
                tr.addEventListener('click', () => markSelectedTr(tr));
                
                const tdIdx = document.createElement('td');
                tdIdx.textContent = idx + 1;
                tdIdx.style.textAlign = 'center';
                tr.appendChild(tdIdx);

                compUserVisibleHeaders.forEach(h => {
                    if (h === 'Month') {
                        const tdMonth = document.createElement('td');
                        tdMonth.textContent = c.Month;
                        tr.appendChild(tdMonth);
                    } else if (h === 'Model') {
                        const tdModel = document.createElement('td');
                        tdModel.textContent = c.Model || '-';
                        tr.appendChild(tdModel);
                    } else if (h === 'ParentMat') {
                        const tdParent = document.createElement('td');
                        tdParent.textContent = c.ParentMat || '-';
                        tr.appendChild(tdParent);
                    } else if (h === 'DirectParent') {
                        // 완제품 바로 아래가 아니라 서브 조립품(ASSY) 안에 들어가는 부품일 때만 표시
                        const tdDirect = document.createElement('td');
                        const dp = c.DirectParent || '';
                        tdDirect.textContent = dp && dp !== c.ParentMat ? dp : '-';
                        if (dp && dp !== c.ParentMat) tdDirect.title = `이 부품은 ${dp} 조립품의 하위 부품입니다.`;
                        tr.appendChild(tdDirect);
                    } else if (h === 'SalesDoc') {
                        const tdSalesDoc = document.createElement('td');
                        tdSalesDoc.textContent = c.SalesDoc || '-';
                        tr.appendChild(tdSalesDoc);
                    } else if (h === 'Serial') {
                        const tdSerial = document.createElement('td');
                        tdSerial.textContent = c.Serial || '-';
                        tr.appendChild(tdSerial);
                    } else if (h === 'Component') {
                        const tdComp = document.createElement('td');
                        tdComp.textContent = c.Component || '-';
                        tdComp.style.fontWeight = '600';
                        tdComp.style.fontVariantNumeric = 'tabular-nums';
                        tr.appendChild(tdComp);
                    } else if (h === 'CompDesc') {
                        const tdDesc = document.createElement('td');
                        tdDesc.textContent = c.CompDesc || '-';
                        tr.appendChild(tdDesc);
                    } else if (h === 'Qty') {
                        const tdQty = document.createElement('td');
                        tdQty.textContent = c.Qty.toLocaleString();
                        tdQty.style.textAlign = 'right';
                        tdQty.style.fontWeight = 'bold';
                        tr.appendChild(tdQty);
                    } else if (h === 'WareCtrl') {
                        const tdWare = document.createElement('td');
                        tdWare.style.textAlign = 'center';
                        if (c.WareCtrl) {
                            const descStr = c.WareCtrlDesc ? ` (${c.WareCtrlDesc})` : '';
                            tdWare.innerHTML = `<span class="badge" style="background: ${c.IsUnitA ? 'rgba(245, 158, 11, 0.2)' : 'var(--surface-hover)'}; color: ${c.IsUnitA ? '#f59e0b' : 'var(--text-secondary)'}; border: 1px solid ${c.IsUnitA ? 'rgba(245, 158, 11, 0.4)' : 'var(--border-color)'}; font-weight: 600;">${c.WareCtrl}${descStr}</span>`;
                        } else {
                            tdWare.textContent = '-';
                            tdWare.style.color = 'var(--text-secondary)';
                        }
                        tr.appendChild(tdWare);
                    } else if (h === 'Category') {
                        const tdPilot = document.createElement('td');
                        tdPilot.style.textAlign = 'center';
                        if (c.IsUnitA) {
                            const wCtrlLabel = c.WareCtrl ? ` (${c.WareCtrl})` : '';
                            tdPilot.innerHTML = `<span class="badge" style="background: rgba(245, 158, 11, 0.2); color: #f59e0b; border: 1px solid rgba(245, 158, 11, 0.4); font-weight: 600;">⭐ A급 유니트${wCtrlLabel}</span>`;
                        } else if (c.IsSq) {
                            tdPilot.innerHTML = '<span class="badge" style="background: rgba(239, 68, 68, 0.15); color: #ef4444; border: 1px solid rgba(239, 68, 68, 0.4);">초도품(SQ)</span>';
                        } else if (c.IsNoHistory) {
                            tdPilot.innerHTML = '<span class="badge" style="background: rgba(245, 158, 11, 0.15); color: #f59e0b; border: 1px solid rgba(245, 158, 11, 0.4);">시스템 생산 이력X</span>';
                        } else if (c.IsInhouse) {
                            const typeBadge = c.ProcType === 'E' ? '사내 가공품(E)' : (c.Plant === '1842' ? '외주 가공품(44)' : '사내 가공품');
                            tdPilot.innerHTML = `<span class="badge" style="background: rgba(16, 185, 129, 0.15); color: #10b981; border: 1px solid rgba(16, 185, 129, 0.3); font-weight: 600;">${typeBadge}</span>`;
                        } else {
                            tdPilot.innerHTML = '<span class="badge" style="background: rgba(148, 163, 184, 0.15); color: #94a3b8; border: 1px solid rgba(148, 163, 184, 0.3);">구매품(F)</span>';
                        }
                        tr.appendChild(tdPilot);
                    }
                });
                
                frag.appendChild(tr);
            }
            tbody.appendChild(frag);
        }

        function showItemDetail(row, initialTab = 'auto') {
            const overlay = document.getElementById('item-detail-overlay');
            const titleEl = document.getElementById('item-detail-title');
            const bodyEl = document.getElementById('item-detail-body');
            const footerLeft = document.getElementById('item-detail-footer-left');
            
            if (!overlay || !bodyEl) return;
            
            const isPilot = isInitialProduction(row.Model, row.Month);
            
            titleEl.innerHTML = `🔍 <b>[${row.Model || '기종 불명'}]</b> 상세 생산 정보 및 부품 소요(BOM)`;
            bodyEl.innerHTML = '';
            if (footerLeft) footerLeft.innerHTML = '';
            
            let matchedComps = [];
            if (!row.isUnmapped) {
                if (row.Serial && row.Serial !== '-') {
                    matchedComps = compBySerial[row.Serial] || [];
                }
                if (matchedComps.length === 0 && row.SalesDoc && row.SalesDoc !== '-') {
                    matchedComps = compBySalesDoc[row.SalesDoc] || [];
                }
            }

            const inhouseComps = matchedComps.filter(c => !!c.IsInhouse);
            const unitAComps = matchedComps.filter(c => !!c.IsUnitA);
            
            // 1. Info Summary Card
            const infoSection = document.createElement('div');
            infoSection.style.display = 'grid';
            infoSection.style.gridTemplateColumns = 'repeat(auto-fit, minmax(180px, 1fr))';
            infoSection.style.gap = '0.85rem';
            infoSection.style.background = 'var(--surface-hover)';
            infoSection.style.padding = '1.1rem';
            infoSection.style.borderRadius = '8px';
            infoSection.style.border = '1px solid var(--border-color)';
            
            const unitABadge = unitAComps.length > 0 
                ? `<span class="badge" style="background: rgba(245, 158, 11, 0.2); color: #f59e0b; border: 1px solid rgba(245, 158, 11, 0.4); font-weight:700;">포함 (${unitAComps.length}종)</span>`
                : `<span style="color: var(--text-secondary); font-size: 0.88rem;">미포함</span>`;

            const fields = [
                { label: '생산월', val: (row.SapMonth && row.SapMonth !== row.Month) ? `${row.Month} → ${row.SapMonth} (SAP)` : (row.Month || '-') },
                { label: '생산처 (Site)', val: row.Site || '-' },
                { label: '기종분류', val: row.Group || '-' },
                { label: '기종 (Model)', val: row.Model || '-' },
                { label: '품명 (Product)', val: row.Product || row.ProductName || '-' },
                ...(row.MpsProduct ? [{ label: '📝 MPS 계획 (SAP와 다름)', val: `<span style="color:#f59e0b; font-weight:600;">${escapeHtmlText(row.MpsProduct)}</span>${row.MpsModel ? ` <span style="font-size:0.78rem; color:var(--text-secondary);">(기종 ${escapeHtmlText(row.MpsModel)})</span>` : ''}` }] : []),
                { label: '주문번호 (Order)', val: row.OrderNum || '-' },
                { label: 'Sales Doc', val: row.SalesDoc || '-' },
                { label: '고객명 (출하처)', val: escapeHtmlText(row.Customer || '-') },
                { label: '시리얼번호 (Serial)', val: row.Serial || '-' },
                { label: '시작일', val: row.StartDate || '-' },
                { label: '구분', val: isPilot ? '<span class="badge" style="background: rgba(245, 158, 11, 0.2); color: #f59e0b; border: 1px solid rgba(245, 158, 11, 0.4); font-weight:600;">초도품</span>' : '<span class="badge" style="background: rgba(16, 185, 129, 0.15); color: #10b981; border: 1px solid rgba(16, 185, 129, 0.3); font-weight:600;">양산품</span>' },
                { label: '⭐ A급 유니트(PS/PZ)', val: unitABadge }
            ];
            
            fields.forEach(f => {
                const itemDiv = document.createElement('div');
                itemDiv.innerHTML = `
                    <div style="font-size: 0.72rem; color: var(--text-secondary); font-weight:600; text-transform:uppercase;">${f.label}</div>
                    <div style="font-size: 0.92rem; color: var(--text-primary); font-weight:500; margin-top: 2px;">${f.val}</div>
                `;
                infoSection.appendChild(itemDiv);
            });
            bodyEl.appendChild(infoSection);

            // 1-1. CV Note (ZPPM6860_1 특별 시방·설변 메모, 남산 자체 라인 S/O)
            const cvSection = buildCvNoteSection(row.SalesDoc);
            if (cvSection) bodyEl.appendChild(cvSection);

            // 2. Banner & Quick 'A급 유니트 확인' Button (if A급 유니트 exist)
            if (unitAComps.length > 0) {
                const unitABanner = document.createElement('div');
                unitABanner.style.cssText = 'display: flex; align-items: center; justify-content: space-between; padding: 0.65rem 1rem; background: rgba(245, 158, 11, 0.1); border: 1px solid rgba(245, 158, 11, 0.35); border-radius: 8px; margin-top: -0.25rem;';
                unitABanner.innerHTML = `
                    <div style="display: flex; align-items: center; gap: 8px; font-size: 0.88rem; font-weight: 600; color: #f59e0b;">
                        <span style="font-size: 1.15rem;">⭐</span>
                        <span>창고관리자(PS/PZ) <b>A급 유니트</b>가 총 <b>${unitAComps.length}종</b> 포함되어 있습니다.</span>
                    </div>
                    <button id="btn-quick-view-unita" style="background: linear-gradient(135deg, #f59e0b, #d97706); color: white; border: none; padding: 0.45rem 1rem; border-radius: 6px; font-weight: 700; font-size: 0.85rem; cursor: pointer; display: inline-flex; align-items: center; gap: 5px; box-shadow: 0 2px 6px rgba(245, 158, 11, 0.35); transition: all 0.15s ease;">
                        ⭐ A급 유니트 확인
                    </button>
                `;
                bodyEl.appendChild(unitABanner);

                if (footerLeft) {
                    footerLeft.innerHTML = `
                        <button id="footer-btn-quick-unita" class="btn" style="background: linear-gradient(135deg, #f59e0b, #d97706); color: white; border: none; font-weight: 600; padding: 0.55rem 1.1rem; display: flex; align-items: center; gap: 6px; font-size: 0.85rem; box-shadow: 0 2px 5px rgba(245, 158, 11, 0.3); cursor: pointer;">
                            ⭐ A급 유니트 확인 (${unitAComps.length}종)
                        </button>
                    `;
                }
            }
            
            // 3. Segmented Tabs
            const tabHeader = document.createElement('div');
            tabHeader.style.cssText = 'display: flex; gap: 0.5rem; align-items: center; border-bottom: 1px solid var(--border-color); padding-bottom: 0.5rem; margin-top: 0.25rem;';
            
            const btnInhouse = document.createElement('button');
            const btnUnitA = document.createElement('button');
            const btnAll = document.createElement('button');
            
            btnInhouse.textContent = `🔩 사내 가공품 (${inhouseComps.length}종)`;
            btnUnitA.textContent = `⭐ A급 유니트 (${unitAComps.length}종)`;
            btnAll.textContent = `📋 전체 내역 (${matchedComps.length}종)`;
            
            [btnInhouse, btnUnitA, btnAll].forEach(btn => {
                btn.style.cssText = 'padding: 0.45rem 0.95rem; border-radius: 6px; border: 1px solid var(--border-color); background: var(--surface-color); color: var(--text-secondary); font-size: 0.85rem; font-weight: 600; cursor: pointer; transition: all 0.2s ease;';
            });
            
            tabHeader.appendChild(btnInhouse);
            tabHeader.appendChild(btnUnitA);
            tabHeader.appendChild(btnAll);
            bodyEl.appendChild(tabHeader);
            
            // 4. Content container
            const contentContainer = document.createElement('div');
            bodyEl.appendChild(contentContainer);
            
            let currentTab = 'inhouse';
            if (initialTab === 'unita') currentTab = 'unita';
            else if (initialTab === 'inhouse') currentTab = 'inhouse';
            else if (initialTab === 'all') currentTab = 'all';
            else {
                if (inhouseComps.length === 0 && unitAComps.length > 0) currentTab = 'unita';
                else currentTab = 'inhouse';
            }
            
            function renderTableForTab(tabKey) {
                currentTab = tabKey;
                
                // Style tabs
                btnInhouse.style.background = tabKey === 'inhouse' ? 'var(--accent-color)' : 'var(--surface-color)';
                btnInhouse.style.color = tabKey === 'inhouse' ? 'white' : 'var(--text-secondary)';
                btnInhouse.style.borderColor = tabKey === 'inhouse' ? 'var(--accent-color)' : 'var(--border-color)';
                
                btnUnitA.style.background = tabKey === 'unita' ? 'linear-gradient(135deg, #f59e0b, #d97706)' : 'var(--surface-color)';
                btnUnitA.style.color = tabKey === 'unita' ? 'white' : 'var(--text-secondary)';
                btnUnitA.style.borderColor = tabKey === 'unita' ? '#f59e0b' : 'var(--border-color)';
                
                btnAll.style.background = tabKey === 'all' ? 'var(--text-primary)' : 'var(--surface-color)';
                btnAll.style.color = tabKey === 'all' ? 'var(--bg-color)' : 'var(--text-secondary)';
                btnAll.style.borderColor = tabKey === 'all' ? 'var(--text-primary)' : 'var(--border-color)';
                
                contentContainer.innerHTML = '';
                
                let targetList = [];
                if (tabKey === 'inhouse') targetList = inhouseComps;
                else if (tabKey === 'unita') targetList = unitAComps;
                else targetList = matchedComps;
                
                if (targetList.length === 0) {
                    const emptyDiv = document.createElement('div');
                    emptyDiv.style.textAlign = 'center';
                    emptyDiv.style.padding = '2.5rem 1rem';
                    emptyDiv.style.color = 'var(--text-secondary)';
                    emptyDiv.style.background = 'rgba(255,255,255,0.01)';
                    emptyDiv.style.border = '1px dashed var(--border-color)';
                    emptyDiv.style.borderRadius = '8px';
                    if (tabKey === 'unita') {
                        emptyDiv.innerHTML = '⭐ 등록된 <b>A급 유니트(창고관리자 PS/PZ)</b> 소요 내역이 없습니다.';
                    } else if (tabKey === 'inhouse') {
                        emptyDiv.innerHTML = '🔩 등록된 <b>사내 가공품</b> 소요 내역이 없습니다.';
                    } else {
                        emptyDiv.innerHTML = '매칭된 하위 소요 내역이 없습니다.';
                    }
                    contentContainer.appendChild(emptyDiv);
                    return;
                }
                
                const tableWrapper = document.createElement('div');
                tableWrapper.className = 'table-container active';
                tableWrapper.style.border = '1px solid var(--border-color)';
                tableWrapper.style.borderRadius = '8px';
                tableWrapper.style.maxHeight = '320px';
                tableWrapper.style.overflowY = 'auto';
                
                const table = document.createElement('table');
                table.style.width = '100%';
                table.style.borderCollapse = 'collapse';
                
                let theadHtml = '';
                if (tabKey === 'unita') {
                    theadHtml = `
                        <thead>
                            <tr>
                                <th style="padding: 0.55rem 0.8rem; text-align: left;">유니트 품번</th>
                                <th style="padding: 0.55rem 0.8rem; text-align: left;">유니트 품명</th>
                                <th style="padding: 0.55rem 0.8rem; text-align: center; width: 115px;">창고관리자</th>
                                <th style="padding: 0.55rem 0.8rem; text-align: right; width: 90px;">소요량</th>
                                <th style="padding: 0.55rem 0.8rem; text-align: left; width: 110px;">소요예정일</th>
                            </tr>
                        </thead>
                    `;
                } else if (tabKey === 'inhouse') {
                    theadHtml = `
                        <thead>
                            <tr>
                                <th style="padding: 0.55rem 0.8rem; text-align: left;">가공품 품번</th>
                                <th style="padding: 0.55rem 0.8rem; text-align: left;">가공품명</th>
                                <th style="padding: 0.55rem 0.8rem; text-align: right; width: 100px;">소요량</th>
                                <th style="padding: 0.55rem 0.8rem; text-align: left; width: 120px;">소요예정일</th>
                            </tr>
                        </thead>
                    `;
                } else {
                    theadHtml = `
                        <thead>
                            <tr>
                                <th style="padding: 0.55rem 0.8rem; text-align: left;">품번</th>
                                <th style="padding: 0.55rem 0.8rem; text-align: left;">품명</th>
                                <th style="padding: 0.55rem 0.8rem; text-align: center; width: 115px;">분류</th>
                                <th style="padding: 0.55rem 0.8rem; text-align: right; width: 90px;">소요량</th>
                                <th style="padding: 0.55rem 0.8rem; text-align: left; width: 110px;">소요예정일</th>
                            </tr>
                        </thead>
                    `;
                }
                
                table.innerHTML = theadHtml + '<tbody></tbody><tfoot></tfoot>';
                const tbody = table.querySelector('tbody');
                const tfoot = table.querySelector('tfoot');
                
                // Aggregate
                const aggregated = {};
                let sumQty = 0;
                targetList.forEach(c => {
                    const key = `${c.Component}||${c.CompDesc}`;
                    if (!aggregated[key]) {
                        aggregated[key] = { ...c, Qty: 0 };
                    }
                    aggregated[key].Qty += c.Qty;
                });
                
                Object.values(aggregated).forEach(c => {
                    sumQty += c.Qty;
                    const tr = document.createElement('tr');
                    
                    if (tabKey === 'unita') {
                        const wareBadge = `<span class="badge" style="background: rgba(245, 158, 11, 0.2); color: #f59e0b; border: 1px solid rgba(245, 158, 11, 0.4); font-weight: 600;">${c.WareCtrl || 'PS/PZ'}${c.WareCtrlDesc ? ' ' + c.WareCtrlDesc : ''}</span>`;
                        tr.innerHTML = `
                            <td style="padding: 0.55rem 0.8rem; font-weight: 600; font-variant-numeric: tabular-nums;">${c.Component}</td>
                            <td style="padding: 0.55rem 0.8rem; font-weight: 500;">${c.CompDesc}</td>
                            <td style="padding: 0.55rem 0.8rem; text-align: center;">${wareBadge}</td>
                            <td style="padding: 0.55rem 0.8rem; text-align: right; font-weight: bold; color: #f59e0b;">${c.Qty.toLocaleString()}</td>
                            <td style="padding: 0.55rem 0.8rem; color: var(--text-secondary);">${c.ReqDate || '-'}</td>
                        `;
                    } else if (tabKey === 'inhouse') {
                        tr.innerHTML = `
                            <td style="padding: 0.55rem 0.8rem; font-weight: 600; font-variant-numeric: tabular-nums;">${c.Component}</td>
                            <td style="padding: 0.55rem 0.8rem;">${c.CompDesc}</td>
                            <td style="padding: 0.55rem 0.8rem; text-align: right; font-weight: bold; color: var(--success);">${c.Qty.toLocaleString()}</td>
                            <td style="padding: 0.55rem 0.8rem; color: var(--text-secondary);">${c.ReqDate || '-'}</td>
                        `;
                    } else {
                        const catBadge = c.IsUnitA 
                            ? `<span class="badge" style="background: rgba(245, 158, 11, 0.2); color: #f59e0b; border: 1px solid rgba(245, 158, 11, 0.4); font-weight: 600;">⭐ A급(${c.WareCtrl || 'PS/PZ'})</span>`
                            : (c.IsInhouse
                                ? `<span class="badge" style="background: rgba(16, 185, 129, 0.15); color: #10b981; border: 1px solid rgba(16, 185, 129, 0.3); font-weight: 600;">사내(E)</span>`
                                : `<span class="badge" style="background: rgba(148, 163, 184, 0.15); color: #94a3b8; border: 1px solid rgba(148, 163, 184, 0.3);">구매(F)</span>`);
                        const qtyColor = c.IsUnitA ? '#f59e0b' : 'var(--success)';
                        tr.innerHTML = `
                            <td style="padding: 0.55rem 0.8rem; font-weight: 600; font-variant-numeric: tabular-nums;">${c.Component}</td>
                            <td style="padding: 0.55rem 0.8rem;">${c.CompDesc}</td>
                            <td style="padding: 0.55rem 0.8rem; text-align: center;">${catBadge}</td>
                            <td style="padding: 0.55rem 0.8rem; text-align: right; font-weight: bold; color: ${qtyColor};">${c.Qty.toLocaleString()}</td>
                            <td style="padding: 0.55rem 0.8rem; color: var(--text-secondary);">${c.ReqDate || '-'}</td>
                        `;
                    }
                    tbody.appendChild(tr);
                });
                
                // Add total summary in tfoot
                const trFoot = document.createElement('tr');
                trFoot.style.background = 'var(--surface-hover)';
                trFoot.style.fontWeight = 'bold';
                trFoot.style.borderTop = '2px solid var(--border-color)';
                const colspan = (tabKey === 'inhouse') ? 2 : 3;
                trFoot.innerHTML = `
                    <td colspan="${colspan}" style="padding: 0.55rem 0.8rem; text-align: right; color: var(--text-secondary);">총 소요량 합계:</td>
                    <td style="padding: 0.55rem 0.8rem; text-align: right; color: ${tabKey === 'unita' ? '#f59e0b' : 'var(--success)'}; font-size: 1rem;">${sumQty.toLocaleString()}</td>
                    <td></td>
                `;
                tfoot.appendChild(trFoot);
                
                tableWrapper.appendChild(table);
                contentContainer.appendChild(tableWrapper);
            }
            
            btnInhouse.onclick = () => renderTableForTab('inhouse');
            btnUnitA.onclick = () => renderTableForTab('unita');
            btnAll.onclick = () => renderTableForTab('all');
            
            const quickBtn = document.getElementById('btn-quick-view-unita');
            if (quickBtn) {
                quickBtn.onclick = () => renderTableForTab('unita');
            }
            const footerQuickBtn = document.getElementById('footer-btn-quick-unita');
            if (footerQuickBtn) {
                footerQuickBtn.onclick = () => renderTableForTab('unita');
            }
            
            renderTableForTab(currentTab);
            
            overlay.style.display = 'flex';
            document.body.style.overflow = 'hidden';
        }

        function closeItemDetail() {
            document.getElementById('item-detail-overlay').style.display = 'none';
            document.body.style.overflow = '';
        }

        function exportComponentToExcel() {
            const hasComponent = (sapData['component_1842'] && sapData['component_1842'].length > 0) || (sapData['component_1840'] && sapData['component_1840'].length > 0);
            if (!hasComponent) {
                alert("내보낼 가공품 소요 데이터가 없습니다.");
                return;
            }
            
            const filteredComps = filterComponentData();
            if (commSortRequired()) {
                // Keep current sort order in export as well
                filteredComps.sort((a, b) => {
                    let valA = a[compSortKey];
                    let valB = b[compSortKey];
                    if (compSortKey === 'Category') {
                        valA = a.IsSq ? '1_SQ' : (a.IsNoHistory ? '2_NoHistory' : '3_Mass');
                        valB = b.IsSq ? '1_SQ' : (b.IsNoHistory ? '2_NoHistory' : '3_Mass');
                    } else if (compSortKey === 'Month') {
                        valA = a.ProdYm || getMonthOrder(a.Month);
                        valB = b.ProdYm || getMonthOrder(b.Month);
                    }
                    if (typeof valA === 'number' && typeof valB === 'number') {
                        return compSortDirection === 'asc' ? valA - valB : valB - valA;
                    }
                    valA = (valA || '').toString().toUpperCase();
                    valB = (valB || '').toString().toUpperCase();
                    if (valA < valB) return compSortDirection === 'asc' ? -1 : 1;
                    if (valA > valB) return compSortDirection === 'asc' ? 1 : -1;
                    return 0;
                });
            }
            function commSortRequired() {
                return !!(compSortKey && compSortDirection);
            }

            const exportData = [];
            filteredComps.forEach(c => {
                let typeLabel = '사내 가공품';
                if (c.IsUnitA) typeLabel = `A급 유니트 (${c.WareCtrl || 'PS/PZ'})`;
                else if (c.IsSq) typeLabel = '초도품(SQ)';
                else if (c.IsNoHistory) typeLabel = '시스템 생산 이력X';
                else if (c.ProcType === 'E') typeLabel = '사내 가공품(E)';
                else if (c.Plant === '1842') typeLabel = '외주 가공품(44)';
                else if (!c.IsInhouse) typeLabel = '구매품(F)';
                
                const rowObj = {};
                compUserVisibleHeaders.forEach(h => {
                    if (h === 'Month') rowObj['생산월'] = c.Month || '';
                    else if (h === 'Model') rowObj['기종'] = c.Model || '';
                    else if (h === 'ParentMat') rowObj['완제품 품번 (Material)'] = c.ParentMat || '';
                    else if (h === 'DirectParent') rowObj['상위 조립품 (Parent Mat.)'] = (c.DirectParent && c.DirectParent !== c.ParentMat) ? c.DirectParent : '';
                    else if (h === 'SalesDoc') rowObj['Sales Doc'] = c.SalesDoc || '';
                    else if (h === 'Serial') rowObj['시리얼번호'] = c.Serial || '';
                    else if (h === 'Component') rowObj['가공품 품번 (Component)'] = c.Component || '';
                    else if (h === 'CompDesc') rowObj['가공품명 (Description)'] = c.CompDesc || '';
                    else if (h === 'Qty') rowObj['소요량 (Qty)'] = c.Qty;
                    else if (h === 'WareCtrl') rowObj['창고관리자'] = c.WareCtrl ? (c.WareCtrlDesc ? `${c.WareCtrl} (${c.WareCtrlDesc})` : c.WareCtrl) : '';
                    else if (h === 'Category') rowObj['구분'] = typeLabel;
                });
                exportData.push(rowObj);
            });
            
            if (exportData.length === 0) {
                alert("내보낼 데이터가 없습니다.");
                return;
            }
            
            const ws = XLSX.utils.json_to_sheet(exportData);
            
            // Add sum total at bottom
            const totalQty = exportData.reduce((sum, item) => sum + (item["소요량 (Qty)"] || 0), 0);
            
            XLSX.utils.sheet_add_aoa(ws, [
                ["조회된 총 소요량 합계", "", "", "", "", "", "", totalQty, ""]
            ], { origin: -1 });
            
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "가공품 소요 현황");
            
            const dateStr = new Date().toISOString().slice(0, 10);
            XLSX.writeFile(wb, `가공품_소요_현황_${dateStr}.xlsx`);
        }

        setTimeout(() => {
            renderPivotGroupList();
        }, 1000);

    
        // ==========================================
        // [P03/P04 초도품 리스트] 담당자(Inv.Manager) 미등록 P03/P04 품번 누적 리스트 (자재마스터 일괄 변경용)
        // ==========================================
        let newPartListData = [];

        async function openNewPartList() {
            try {
                const res = await fetch('/api/new-parts');
                const data = await res.json();
                if (!data.success) { alert('리스트를 불러오지 못했습니다: ' + (data.error || '')); return; }
                newPartListData = data.parts || [];
            } catch (e) {
                alert('리스트를 불러오지 못했습니다: ' + e.message);
                return;
            }
            const wrap = document.createElement('div');
            wrap.innerHTML = `
                <style>
                    .np-input { padding: 0.32rem 0.55rem; border-radius: 6px; border: 1px solid var(--border-color); background: var(--surface-color); color: var(--text-primary); font-size: 0.78rem; }
                    .np-btn { padding: 0.34rem 0.7rem; border-radius: 6px; border: 1px solid var(--border-color); background: var(--surface-hover); color: var(--text-primary); font-size: 0.76rem; font-weight: 700; cursor: pointer; }
                    .np-primary { background: #059669; border-color: #059669; color: #fff; }
                </style>
                <div style="font-size: 0.8rem; color: var(--text-secondary); margin-bottom: 0.6rem; line-height: 1.6;">
                    MRP Controller <b>P03(유니트)</b> · <b>P04(가공품)</b> 중 SAP <b>담당자(Inv.Manager)가 비어 있는 품번</b>을 동기화할 때마다 누적합니다.
                    자재마스터 변경을 끝낸 품번은 <b>완료 표시</b>하세요. 이후 SAP에 담당자가 등록되면 자동으로 "SAP 등록 확인"이 됩니다.
                </div>
                <div style="display: flex; gap: 6px; flex-wrap: wrap; align-items: center; margin-bottom: 0.6rem;">
                    <select id="np-status" class="np-input">
                        <option value="pending">미처리만</option>
                        <option value="all">전체</option>
                        <option value="done">완료</option>
                        <option value="registered">SAP 등록 확인</option>
                    </select>
                    <select id="np-mrp" class="np-input">
                        <option value="ALL">P03 + P04</option>
                        <option value="P03">P03 유니트</option>
                        <option value="P04">P04 가공품</option>
                    </select>
                    <input id="np-search" class="np-input" placeholder="품번 · 품명 · 기종 검색" style="min-width: 190px;">
                    <span id="np-count" style="font-size: 0.78rem; color: var(--text-secondary);"></span>
                    <span style="flex: 1;"></span>
                    <button class="np-btn" onclick="copyNewParts(true)">📋 선택 품번 복사</button>
                    <button class="np-btn" onclick="copyNewParts(false)">📋 목록 전체 복사</button>
                    <button class="np-btn" onclick="window.open('/api/new-parts/excel?scope=pending')">📥 엑셀(미처리)</button>
                    <button class="np-btn" onclick="window.open('/api/new-parts/excel?scope=all')">📥 엑셀(전체)</button>
                    <button class="np-btn np-primary" onclick="setNewPartStatus('done')">✅ 선택 완료 표시</button>
                    <button class="np-btn" onclick="setNewPartStatus('pending')">↩ 완료 취소</button>
                </div>
                <div style="max-height: 62vh; overflow: auto; border: 1px solid var(--border-color); border-radius: 6px;">
                    <table style="width: 100%; border-collapse: collapse; font-size: 0.8rem;">
                        <thead style="position: sticky; top: 0; background: var(--surface-hover);">
                            <tr>
                                <th style="padding: 6px; width: 30px;"><input type="checkbox" id="np-check-all"></th>
                                <th style="padding: 6px; text-align: left;">품번</th>
                                <th style="padding: 6px; text-align: left;">품명</th>
                                <th style="padding: 6px;">MRP</th>
                                <th style="padding: 6px;">플랜트</th>
                                <th style="padding: 6px;">최초 생산월</th>
                                <th style="padding: 6px;">호기 수</th>
                                <th style="padding: 6px; text-align: left;">기종 예시</th>
                                <th style="padding: 6px;">처음 발견</th>
                                <th style="padding: 6px; text-align: left;" title="이전 차수 품번의 담당자, 없으면 같은 기종·품목 등록 품번으로 추정한 담당자">추천 담당자</th>
                                <th style="padding: 6px;">상태</th>
                            </tr>
                        </thead>
                        <tbody id="np-tbody"></tbody>
                    </table>
                </div>`;
            openAppModal('📒 P03/P04 초도품 리스트 (담당자 미등록 · 누적)', wrap);
            ['np-status', 'np-mrp'].forEach(id => { document.getElementById(id).onchange = renderNewPartList; });
            document.getElementById('np-search').oninput = renderNewPartList;
            document.getElementById('np-check-all').onchange = (e) => {
                document.querySelectorAll('#np-tbody input[type="checkbox"]').forEach(cb => { cb.checked = e.target.checked; });
            };
            renderNewPartList();
        }

        function npSuggestionHtml(sg) {
            if (!sg || !sg.code) return '<span style="color: var(--text-secondary);">-</span>';
            const isRev = sg.method === '이전 차수';
            const color = isRev ? '#059669' : (sg.confidence === '높음' ? '#2563eb' : sg.confidence === '보통' ? '#d97706' : '#94a3b8');
            const tag = isRev ? '이전 차수' : `추정·${sg.confidence}`;
            const tip = `${sg.method}: ${sg.basis}`;
            return `<span title="${escapeHtmlText(tip)}"><b style="font-family: Consolas, monospace;">${escapeHtmlText(sg.code)}</b> ${escapeHtmlText(sg.name || '')}
                <span style="font-size: 0.7rem; font-weight: 700; color: ${color}; border: 1px solid ${color}; border-radius: 4px; padding: 0 4px; margin-left: 3px;">${tag}</span></span>`;
        }

        function getFilteredNewParts() {
            const st = document.getElementById('np-status')?.value || 'pending';
            const mrp = document.getElementById('np-mrp')?.value || 'ALL';
            const q = (document.getElementById('np-search')?.value || '').trim().toLowerCase();
            return newPartListData.filter(p => {
                const isReg = !!p.sapRegisteredAt;
                if (st === 'pending' && (p.status === 'done' || isReg)) return false;
                if (st === 'done' && p.status !== 'done') return false;
                if (st === 'registered' && !isReg) return false;
                if (mrp !== 'ALL' && p.mrp !== mrp) return false;
                if (q && !(`${p.comp} ${p.desc} ${(p.models || []).join(' ')}`.toLowerCase().includes(q))) return false;
                return true;
            });
        }

        function renderNewPartList() {
            const list = getFilteredNewParts();
            const tb = document.getElementById('np-tbody');
            if (!tb) return;
            const fmtYm = ym => ym ? `${String(ym).slice(2, 4)}.${String(ym).slice(4, 6)}` : '-';
            tb.innerHTML = list.length === 0
                ? '<tr><td colspan="11" style="padding: 20px; text-align: center; color: var(--text-secondary);">해당하는 품번이 없습니다.</td></tr>'
                : list.map(p => {
                    const stHtml = p.status === 'done'
                        ? '<span style="color: #059669; font-weight: 700;">완료</span>'
                        : (p.sapRegisteredAt
                            ? `<span style="color: #2563eb; font-weight: 700;" title="${escapeHtmlText(p.sapInvManager || '')}">SAP 등록 확인</span>`
                            : '<span style="color: #dc2626; font-weight: 700;">미처리</span>');
                    return `<tr style="border-top: 1px solid var(--border-color);">
                        <td style="padding: 5px 6px; text-align: center;"><input type="checkbox" value="${escapeHtmlText(p.comp)}"></td>
                        <td style="padding: 5px 6px; font-weight: 700; white-space: nowrap;">${escapeHtmlText(p.comp)}</td>
                        <td style="padding: 5px 6px;">${escapeHtmlText(p.desc)}</td>
                        <td style="padding: 5px 6px; text-align: center; font-weight: 700; color: ${p.mrp === 'P03' ? '#7c3aed' : '#475569'};">${escapeHtmlText(p.mrp)}</td>
                        <td style="padding: 5px 6px; text-align: center;">${escapeHtmlText((p.plants || []).join(', '))}</td>
                        <td style="padding: 5px 6px; text-align: center;">${fmtYm(p.firstProdYm)}</td>
                        <td style="padding: 5px 6px; text-align: center;">${p.machineCount || 0}</td>
                        <td style="padding: 5px 6px; color: var(--text-secondary);">${escapeHtmlText((p.models || []).slice(0, 4).join(', '))}</td>
                        <td style="padding: 5px 6px; text-align: center; white-space: nowrap;">${(p.firstSeenAt || '').slice(5, 10).replace('-', '/')}</td>
                        <td style="padding: 5px 6px; white-space: nowrap;">${npSuggestionHtml(p.suggestion)}</td>
                        <td style="padding: 5px 6px; text-align: center; white-space: nowrap;">${stHtml}</td>
                    </tr>`;
                }).join('');
            const pend = newPartListData.filter(p => p.status !== 'done' && !p.sapRegisteredAt).length;
            const cnt = document.getElementById('np-count');
            if (cnt) cnt.textContent = `표시 ${list.length}건 · 미처리 ${pend} / 누적 ${newPartListData.length}`;
            const ca = document.getElementById('np-check-all');
            if (ca) ca.checked = false;
        }

        function getCheckedNewParts() {
            return [...document.querySelectorAll('#np-tbody input[type="checkbox"]:checked')].map(cb => cb.value);
        }

        function copyNewParts(selectedOnly) {
            const comps = selectedOnly ? getCheckedNewParts() : getFilteredNewParts().map(p => p.comp);
            if (comps.length === 0) { alert(selectedOnly ? '복사할 품번을 체크해 주세요.' : '목록에 품번이 없습니다.'); return; }
            const text = comps.join('\r\n');
            const msg = `📋 품번 ${comps.length}개를 복사했습니다. SAP 다중선택(클립보드 붙여넣기)에 사용하세요.`;
            if (navigator.clipboard && window.isSecureContext) {
                navigator.clipboard.writeText(text).then(() => showToast(msg)).catch(() => fallbackCopyText(text, msg, true));
            } else {
                fallbackCopyText(text, msg, true);
            }
        }

        async function setNewPartStatus(status) {
            const comps = getCheckedNewParts();
            if (comps.length === 0) { alert('품번을 체크해 주세요.'); return; }
            try {
                const res = await fetch('/api/new-parts/status', {
                    method: 'POST',
                    headers: getAdminHeaders({ 'Content-Type': 'application/json' }),
                    body: JSON.stringify({ components: comps, status })
                });
                const data = await res.json();
                if (!res.ok || !data.success) { alert('변경 실패: ' + (data.error || '권한 없음')); return; }
                newPartListData = data.parts || [];
                renderNewPartList();
                showToast(status === 'done' ? `✅ ${data.updated}건 완료 표시` : `↩ ${data.updated}건 완료 취소`);
            } catch (e) {
                alert('변경 실패: ' + e.message);
            }
        }
