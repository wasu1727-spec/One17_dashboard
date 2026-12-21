// Generate Mock Data
const generateMockData = (count) => {
    const data = [];
    const opds = ['OPD General', 'OPD Cardio', 'OPD Neuro', 'OPD Ortho'];
    const nations = ['Thai', 'Myanmar', 'Lao', 'Cambodian', 'European'];
    const riskGroups = ['Low', 'Medium', 'High'];
    const riskTypes = ['Type A', 'Type B', 'Type C'];
    
    // Some addresses with comma, some without
    const addresses = [
        '123 Sukhumvit, Bangkok, 10110', 
        '456 Silom Road Bangkok', 
        'Village 4, Chiang Mai, 50000', 
        'Phuket Town Center',
        '99/1 Rama 9, Huai Khwang, BKK',
        'Pattaya Chonburi Thailand'
    ];

    for (let i = 1; i <= count; i++) {
        const date = new Date(2026, 9, Math.floor(Math.random() * 30) + 1); // Random date in Oct 2026
        data.push({
            id: `PT-${1000 + i}`,
            date: date.toISOString().split('T')[0],
            addr: addresses[Math.floor(Math.random() * addresses.length)],
            opd: opds[Math.floor(Math.random() * opds.length)],
            nation: nations[Math.floor(Math.random() * nations.length)],
            risk_group: riskGroups[Math.floor(Math.random() * riskGroups.length)],
            risk_type: riskTypes[Math.floor(Math.random() * riskTypes.length)]
        });
    }
    return data;
};

// ==========================================
// GOOGLE SHEETS INTEGRATION
// ==========================================
const SHEET_ID = '1QuI0g0i-91l8KxsBO-3a7Q_1pg6rnq7EMR8qIC7XwTQ';
const SHEET_GVIZ_URL = `https://docs.google.com/spreadsheets/d/${SHEET_ID}/gviz/tq?tqx=responseHandler:parseGoogleSheetJSONP`;
const SHEET_MIGRANT_GID = '642580624';
const SHEET_MIGRANT_JSONP_URL = `https://docs.google.com/spreadsheets/d/${SHEET_ID}/gviz/tq?gid=${SHEET_MIGRANT_GID}&tqx=responseHandler:parseMigrantSheetJSONP`;

// Google Apps Script Web App URL สำหรับบันทึกข้อมูลย้อนกลับเข้า Google Sheet
const DEFAULT_GOOGLE_SCRIPT_WEBAPP_URL = ''; // สามารถวาง URL เว็บแอปไว้ตรงนี้เพื่อให้ทุกเครื่องเชื่อมต่ออัตโนมัติ
let GOOGLE_SCRIPT_WEBAPP_URL = localStorage.getItem('clinic_google_webapp_url') || DEFAULT_GOOGLE_SCRIPT_WEBAPP_URL;

function escapeHtml(str) {
    return String(str === null || str === undefined ? '' : str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

let rawData = [];
let filteredData = [];

// ข้อมูลแท็บผู้ป่วยต่างด้าว (Tb_Migrant)
let activeDatasetTab = 'main'; // 'main' | 'migrant'
let migrantRawData = [];
let migrantFilteredData = [];
let migrantControlsBound = false;

// Global Chart Instances
let charts = {};

// Setup Google Visualization API fallback receiver globally
window.google = window.google || {};
window.google.visualization = window.google.visualization || {};
window.google.visualization.Query = window.google.visualization.Query || {};
window.google.visualization.Query.setResponse = function(response) {
    // ตรวจสอบว่าเป็นข้อมูลจากชีต Config, Tb_Migrant หรือชีตหลัก Data
    const colLabels = (response && response.table && response.table.cols)
        ? response.table.cols.map(c => (c && (c.label || c.id || '')).toLowerCase())
        : [];
    const firstRow = (response && response.table && response.table.rows && response.table.rows[0] && response.table.rows[0].c) || [];
    const firstCell = firstRow[0] && firstRow[0].v ? String(firstRow[0].v).trim().toLowerCase() : '';
    const isConfig = (colLabels.includes('key') && colLabels.includes('value')) || firstCell === 'webapp_url' || firstCell === 'key';
    const isMigrant = colLabels.some(lbl => lbl === 'name_lastname' || lbl === 'tno.' || lbl === 'tb_site');
    if (isConfig && typeof window.parseSharedConfigJSONP === 'function') {
        window.parseSharedConfigJSONP(response);
    } else if (isMigrant && typeof window.parseMigrantSheetJSONP === 'function') {
        window.parseMigrantSheetJSONP(response);
    } else if (typeof window.parseGoogleSheetJSONP === 'function') {
        window.parseGoogleSheetJSONP(response);
    }
};

document.addEventListener('DOMContentLoaded', () => {
    setupDatasetTabs();
    setupExcelImport();
    setupClearAllData();
    loadSharedWebAppConfig();
    loadMigrantSheetData();
    const tbody = document.getElementById('tableBody');
    if (tbody) tbody.innerHTML = '<tr><td colspan="7" style="text-align:center; padding: 40px; color: #9ec5b5;">กำลังโหลดข้อมูลจาก Google Sheets...</td></tr>';

    try {
        // Try fetch API first (if supported or running via web server)
        fetch(`https://docs.google.com/spreadsheets/d/${SHEET_ID}/gviz/tq?tqx=out:json`)
            .then(res => res.text())
            .then(text => {
                // Parse GViz JSON response: /*O_o*/\ngoogle.visualization.Query.setResponse({...});
                const match = text.match(/google\.visualization\.Query\.setResponse\(([\s\S]*)\);?/);
                if (match && match[1]) {
                    const jsonData = JSON.parse(match[1]);
                    window.parseGoogleSheetJSONP(jsonData);
                } else {
                    throw new Error("Unable to parse GViz JSON response format");
                }
            })
            .catch(err => {
                console.warn("Fetch failed (likely local file:// CORS), switching to JSONP script injection:", err);
                loadViaScriptTag();
            });
    } catch (mainErr) {
        loadViaScriptTag();
    }
});

function loadViaScriptTag() {
    const jsonpUrl = SHEET_GVIZ_URL + '&_t=' + new Date().getTime(); // cache buster
    const script = document.createElement('script');
    script.src = jsonpUrl;
    script.onerror = function() {
        showError("ไม่สามารถเชื่อมต่อกับ Google Sheets ได้ โปรดตรวจสอบการเชื่อมต่ออินเทอร์เน็ต");
    };
    document.body.appendChild(script);
}

// Function to extract OPD / IPD department from ADDR string
function extractOpdFromAddr(rawAddr) {
    if (!rawAddr || typeof rawAddr !== 'string') return 'ไม่ระบุ OPD';
    const str = rawAddr.trim();
    const match = str.match(/(OPD|IPD)[^,\d]+/i);
    if (match) {
        return match[0]
            .replace(/^(OPD|IPD)\s*/i, (_, prefix) => prefix.toUpperCase() + ' ')
            .replace(/\s+/g, ' ')
            .trim();
    }
    return 'ไม่ระบุ OPD';
}

function getOpdGroup(opdStr) {
    const s = String(opdStr || '').trim().toUpperCase();
    if (s.startsWith('OPD')) return 'OPD';
    if (s.startsWith('IPD')) return 'IPD';
    return 'UNK';
}

// Extract BMI value from ADDR string (e.g. "IPD แยกโรค,BMI18.3 ,426/39" -> 18.3)
function extractBmiFromAddr(rawAddr) {
    if (!rawAddr || typeof rawAddr !== 'string') return null;
    const match = rawAddr.match(/\bBMI\s*[:=]?\s*(\d{1,2}(?:\.\d{1,2})?)/i);
    if (!match) return null;
    const val = parseFloat(match[1]);
    if (isNaN(val) || val < 10 || val > 70) return null;
    return val;
}

// Interpret BMI using Thai / WHO Asia-Pacific criteria
function interpretBmiThai(bmi) {
    if (bmi === null || bmi === undefined || isNaN(bmi)) return 'ไม่ระบุ BMI';
    if (bmi < 18.5) return 'ผอม (<18.5)';
    if (bmi < 23.0) return 'ปกติ (18.5–22.9)';
    if (bmi < 25.0) return 'ท้วม (23.0–24.9)';
    if (bmi < 30.0) return 'อ้วนระดับ 1 (25.0–29.9)';
    return 'อ้วนระดับ 2 (≥30.0)';
}

// Utility function to format dates to YYYY-MM-DD
function formatDateValue(val) {
    const out = formatDateValueRaw(val);
    // แปลงปี พ.ศ. (เช่น 2568) เป็น ค.ศ.
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(out);
    if (m && parseInt(m[1], 10) > 2400) {
        return `${parseInt(m[1], 10) - 543}-${m[2]}-${m[3]}`;
    }
    return out;
}

function formatDateValueRaw(val) {
    if (!val && val !== 0) return '';
    val = String(val).trim();
    // Google Visualization Date(yyyy, m, d)
    let gMatch = val.match(/Date\((\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
    if (gMatch) {
        let y = gMatch[1];
        let m = String(parseInt(gMatch[2], 10) + 1).padStart(2, '0');
        let d = String(parseInt(gMatch[3], 10)).padStart(2, '0');
        return `${y}-${m}-${d}`;
    }
    // 8 digits: YYYYMMDD e.g. 20251001
    if (/^\d{8}$/.test(val)) {
        return `${val.substring(0,4)}-${val.substring(4,6)}-${val.substring(6,8)}`;
    }
    // YYYY-MM-DD or YYYY/MM/DD
    if (/^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(val)) {
        let parts = val.split(/[-/]/);
        return `${parts[0]}-${parts[1].padStart(2, '0')}-${parts[2].substring(0,2).padStart(2, '0')}`;
    }
    // DD/MM/YYYY or DD-MM-YYYY
    if (/^\d{1,2}[-/]\d{1,2}[-/]\d{4}/.test(val)) {
        let parts = val.split(/[-/]/);
        return `${parts[2]}-${parts[1].padStart(2, '0')}-${parts[0].padStart(2, '0')}`;
    }
    return val;
}

// Callback Function for Google Sheet JSONP
window.parseGoogleSheetJSONP = function(response) {
    try {
        if (!response) {
            showError("ไม่ได้รับข้อมูลจาก Google Sheets");
            return;
        }

        if (response.status === 'error') {
            const msg = response.errors && response.errors[0] ? response.errors[0].message : 'Unknown error';
            showError("Google Sheets Error: " + msg);
            return;
        }

        if (!response.table || !response.table.cols || !response.table.rows) {
            showError("โครงสร้างข้อมูล Google Sheet ไม่ถูกต้อง");
            return;
        }

        const cols = response.table.cols.map(c => c ? (c.label || c.id || '') : '');
        const rows = response.table.rows;

        const getVal = (row, colName) => {
            if (!row || !row.c) return '';
            let idx = cols.findIndex(c => c && c.trim().toLowerCase() === colName.trim().toLowerCase());
            if (idx === -1) {
                idx = cols.findIndex(c => c && c.toLowerCase().includes(colName.toLowerCase()));
            }
            if (idx === -1 || !row.c[idx]) return '';
            const cell = row.c[idx];
            if (cell.v === null || cell.v === undefined) return '';
            let val = (cell.f !== undefined && cell.f !== null) ? String(cell.f).trim() : String(cell.v).trim();
            // Format date columns to YYYY-MM-DD
            if (colName.toLowerCase().includes('date') || colName.toLowerCase().includes('regis')) {
                val = formatDateValue(val);
            }
            return val;
        };

        rawData = rows.map((row, index) => {
            let hn = getVal(row, 'DT07_HN') || getVal(row, 'HN') || getVal(row, 'DT07_NHSO_ID') || getVal(row, 'No') || getVal(row, 'ID') || `PT-${1000 + index + 1}`;
            let name = getVal(row, 'PNAME') || '';
            // กรองข้อมูลรายงานทุกตัวจาก DATE_REGIS
            let date = getVal(row, 'DATE_REGIS') || getVal(row, 'DT07_DATE_REGIS') || getVal(row, 'DT07_START_DATE') || getVal(row, 'START_DATE') || getVal(row, 'Date') || '-';
            
            let addr = getVal(row, 'ADDR') || getVal(row, 'Address');
            let mu = getVal(row, 'MU');
            let tam = getVal(row, 'TAMBON_PATIENT') || getVal(row, 'PTAMBON_NAME');
            let ampRaw = (getVal(row, 'AMPUR_PATIENT') || getVal(row, 'PAMPUR_NAME') || getVal(row, 'AMPUR_NAME')).trim();
            let prov = getVal(row, 'CHANGWAT_PATIENT') || getVal(row, 'PCHANGWAT_NAME') || getVal(row, 'DT07_CHANGWAT');

            let addrParts = [];
            if (addr) addrParts.push(addr);
            if (mu) addrParts.push('ม.' + mu);
            if (tam) addrParts.push('ต.' + tam);
            if (ampRaw) addrParts.push('อ.' + ampRaw);
            if (prov) addrParts.push('จ.' + prov);

            let fullAddr = addrParts.length > 0 ? addrParts.join(' ') : '-';
            let opd = extractOpdFromAddr(addr);
            let bmi = extractBmiFromAddr(addr);
            let bmi_group = interpretBmiThai(bmi);
            let nation = getVal(row, 'NATION') || getVal(row, 'DT07_PEOPLE_TYPE') || getVal(row, 'Nationality') || '-';
            let risk_group = getVal(row, 'RISK_GROUP') || getVal(row, 'Risk Group') || '-';
            let risk_type = getVal(row, 'RISK_TYPE') || getVal(row, 'Risk Type') || '-';

            let ampArea = (ampRaw === 'เมืองเชียงราย' || ampRaw.includes('เมืองเชียงราย')) ? 'ในเขตอำเภอเมืองเชียงราย' : 'นอกเขต';

            let rx_result = getVal(row, 'RX_RESULT') || '-';
            let b24_result = getVal(row, 'B24_RESULT') || '-';
            let summary = getVal(row, 'SUMMARY') || '-';
            let regis_type = getVal(row, 'REGIS_TYPE') || '-';
            let classify = getVal(row, 'CLASSIFY') || '-';
            let afb_result = getVal(row, 'AFB_RESULT') || '-';
            let occ_name_th = getVal(row, 'OCC_NAME_TH') || getVal(row, 'OCC_NAME') || getVal(row, 'OCCUPATION') || '-';
            let group_age_y = getVal(row, 'GROUP_AGE_Y') || getVal(row, 'GROUP_AGE') || getVal(row, 'AGE_GROUP') || getVal(row, 'AGE_Y') || '-';

            return {
                id: hn,
                cid: getVal(row, 'DT07_CID') || getVal(row, 'CID') || '',
                name: name,
                date: date,
                addr: fullAddr,
                rawAddr: addr,
                opd: opd,
                bmi: bmi,
                bmi_group: bmi_group,
                amp: ampArea,
                ampRaw: ampRaw,
                nation: nation,
                risk_group: risk_group,
                risk_type: risk_type,
                rx_result: rx_result,
                b24_result: b24_result,
                summary: summary,
                regis_type: regis_type,
                classify: classify,
                afb_result: afb_result,
                occ_name_th: occ_name_th,
                group_age_y: group_age_y
            };
        });

        rawData = rawData.filter(d => d.id !== '-' && d.id !== 'undefined' && d.id !== '');
        filteredData = [...rawData];
        
        if (rawData.length === 0) {
            showError("ไม่พบข้อมูลผู้ป่วยใน Google Sheet");
            return;
        }
        
        initializeDashboard();
    } catch (err) {
        showError("เกิดข้อผิดพลาดในการประมวลผลข้อมูล: " + err.message);
    }
};

function showError(msg) {
    console.error(msg);
    const tbody = document.getElementById('tableBody');
    if (tbody) {
        tbody.innerHTML = `<tr><td colspan="7" style="text-align:center; color: #ef4444; padding: 40px; font-weight: 500;">${msg}</td></tr>`;
    } else {
        alert(msg);
    }
}

let dashboardListenersBound = false;

function initializeDashboard() {
    try {
        initFilters();
        updateDashboard();

        if (dashboardListenersBound) return;
        dashboardListenersBound = true;

        const btnApply = document.getElementById('applyFilters');
        if (btnApply) btnApply.addEventListener('click', applyFilters);

        const btnReset = document.getElementById('resetFilters');
        if (btnReset) btnReset.addEventListener('click', resetFilters);

        const searchInput = document.getElementById('searchInput');
        if (searchInput) searchInput.addEventListener('input', applySearch);

        const dateStart = document.getElementById('dateStart');
        const dateEnd = document.getElementById('dateEnd');
        if (dateStart) dateStart.addEventListener('keyup', (e) => { if (e.key === 'Enter') applyFilters(); });
        if (dateEnd) dateEnd.addEventListener('keyup', (e) => { if (e.key === 'Enter') applyFilters(); });

        // Helper: wire up chart/table toggle for any card
        function setupToggle(chartBtnId, tableBtnId, chartContId, tableContId, redrawFn) {
            const btnC = document.getElementById(chartBtnId);
            const btnT = document.getElementById(tableBtnId);
            const contC = document.getElementById(chartContId);
            const contT = document.getElementById(tableContId);
            if (!btnC || !btnT) return;
            btnC.addEventListener('click', () => {
                btnC.classList.add('active'); btnT.classList.remove('active');
                if (contC) contC.style.display = 'block';
                if (contT) contT.style.display = 'none';
                if (redrawFn) redrawFn();
            });
            btnT.addEventListener('click', () => {
                btnT.classList.add('active'); btnC.classList.remove('active');
                if (contC) contC.style.display = 'none';
                if (contT) contT.style.display = 'block';
            });
        }

        setupToggle('btnShowOpdChart', 'btnShowOpdTable', 'opdSummaryChartContainer', 'opdSummaryTableContainer', updateOpdSummaryChart);
        setupToggle('btnShowOpdDetailChart', 'btnShowOpdDetailTable', 'opdDetailChartContainer', 'opdDetailTableContainer', updateOpdDetailChart);
        setupToggle('btnShowNationChart', 'btnShowNationTable', 'nationChartContainer', 'nationTableContainer', () => updateCharts());
        setupToggle('btnShowRiskGroupChart', 'btnShowRiskGroupTable', 'riskGroupChartContainer', 'riskGroupTableContainer', updateRiskGroupChart);
        setupToggle('btnShowRiskTypeChart', 'btnShowRiskTypeTable', 'riskTypeChartContainer', 'riskTypeTableContainer', updateRiskTypeChart);
        setupToggle('btnShowAmpurChart', 'btnShowAmpurTable', 'ampurChartContainer', 'ampurTableContainer', updateAmpurChart);
        setupToggle('btnShowRxChart', 'btnShowRxTable', 'rxResultChartContainer', 'rxResultTableContainer', () => updateRxResultChart());
        setupRxResultControls();
        setupToggle('btnShowB24Chart', 'btnShowB24Table', 'b24ResultChartContainer', 'b24ResultTableContainer', () => updateCharts());
        setupToggle('btnShowSummaryChart', 'btnShowSummaryTable', 'summaryChartContainer', 'summaryTableContainer', () => updateCharts());
        setupToggle('btnShowRegisChart', 'btnShowRegisTable', 'regisTypeChartContainer', 'regisTypeTableContainer', () => updateCharts());
        setupToggle('btnShowClassifyChart', 'btnShowClassifyTable', 'classifyChartContainer', 'classifyTableContainer', () => updateCharts());
        setupToggle('btnShowOccChart', 'btnShowOccTable', 'occNameChartContainer', 'occNameTableContainer', () => updateCharts());
        setupToggle('btnShowBmiChart', 'btnShowBmiTable', 'bmiChartContainer', 'bmiTableContainer', updateBmiChart);
        setupToggle('btnShowGroupAgeChart', 'btnShowGroupAgeTable', 'groupAgeChartContainer', 'groupAgeTableContainer', updateGroupAgeChart);
    } catch (err) {
        showError("เกิดข้อผิดพลาดในการเตรียมแดชบอร์ด (initializeDashboard): " + err.message);
    }
}

let inlineFlatpickrInstance = null;
let startFlatpickrInstance = null;
let endFlatpickrInstance = null;
let calendarListenersBound = false;
let calendarRange = { min: '', max: '' };

function initFilters() {
    const opds = [...new Set(rawData.map(d => d.opd))];
    const nations = [...new Set(rawData.map(d => d.nation))];
    const riskGroups = [...new Set(rawData.map(d => d.risk_group))];

    populateSelect('opdFilter', opds);
    populateSelect('nationFilter', nations);
    populateSelect('riskGroupFilter', riskGroups);
    populateRxDeptSelect(opds);

    // กำหนดช่วงวันที่เริ่มต้นและสิ้นสุดของ DATE_REGIS ที่พบในระบบ
    const validDates = rawData
        .map(d => d.date)
        .filter(dt => dt && dt !== '-' && /^\d{4}-\d{2}-\d{2}$/.test(dt))
        .sort();

    const minDate = validDates.length > 0 ? validDates[0] : '';
    const maxDate = validDates.length > 0 ? validDates[validDates.length - 1] : '';

    const infoEl = document.getElementById('dateFilterInfo');
    if (infoEl && minDate && maxDate) {
        infoEl.innerHTML = `📅 ช่วงข้อมูล DATE_REGIS ในระบบ: <br><strong>${minDate}</strong> ถึง <strong>${maxDate}</strong>`;
    }

    // เริ่มต้นระบบปฏิทิน (Inline Calendar & Pop-up Datepickers)
    initCalendarFilter(minDate, maxDate);
}

function initCalendarFilter(minDate, maxDate) {
    const dateStartEl = document.getElementById('dateStart');
    const dateEndEl = document.getElementById('dateEnd');

    // ซ่อน/ตัดส่วนปฏิทินทะเบียน ตัวกรองแผนก สัญชาติ และกลุ่มเสี่ยงออก (กรณีเบราว์เซอร์จำ index.html เก่า)
    const oldCalWrap = document.getElementById('calendarInlineWrapper');
    if (oldCalWrap) oldCalWrap.remove();
    const oldToggleBtn = document.getElementById('btnToggleCalendarView');
    if (oldToggleBtn) oldToggleBtn.remove();
    ['opdFilter', 'nationFilter', 'riskGroupFilter'].forEach(fid => {
        const el = document.getElementById(fid);
        if (el && el.closest) {
            const fg = el.closest('.filter-group');
            if (fg) fg.remove();
        }
    });

    // ล้าง instance ปฏิทินเดิมหากมี
    [inlineFlatpickrInstance, startFlatpickrInstance, endFlatpickrInstance].forEach(inst => {
        if (inst && typeof inst.destroy === 'function') inst.destroy();
    });
    inlineFlatpickrInstance = startFlatpickrInstance = endFlatpickrInstance = null;

    calendarRange = { min: minDate, max: maxDate };
    const presetChips = document.querySelectorAll('.preset-chip');

    if (dateStartEl) {
        dateStartEl.type = 'date';
        if (minDate) dateStartEl.min = minDate;
        if (maxDate) dateStartEl.max = maxDate;
        dateStartEl.value = minDate || '';
    }
    if (dateEndEl) {
        dateEndEl.type = 'date';
        if (minDate) dateEndEl.min = minDate;
        if (maxDate) dateEndEl.max = maxDate;
        dateEndEl.value = maxDate || '';
    }

    if (!calendarListenersBound) {
        calendarListenersBound = true;

        presetChips.forEach(chip => {
            chip.addEventListener('click', () => {
                presetChips.forEach(c => c.classList.remove('active'));
                chip.classList.add('active');
                const preset = chip.getAttribute('data-preset');
                applyDatePreset(preset, calendarRange.min, calendarRange.max);
            });
        });

        const onDateChange = () => {
            presetChips.forEach(c => c.classList.remove('active'));
            applyFilters();
        };
        if (dateStartEl) dateStartEl.addEventListener('change', onDateChange);
        if (dateEndEl) dateEndEl.addEventListener('change', onDateChange);
    }
}

function applyDatePreset(preset, minDate, maxDate) {
    const dateStartEl = document.getElementById('dateStart');
    const dateEndEl = document.getElementById('dateEnd');
    let start = '';
    let end = '';

    if (preset === 'all') {
        start = minDate || '';
        end = maxDate || '';
    } else if (preset === 'oct25') {
        start = '2025-10-01';
        end = '2025-10-31';
    } else if (preset === 'month') {
        const now = new Date();
        const y = now.getFullYear();
        const m = String(now.getMonth() + 1).padStart(2, '0');
        const lastDay = new Date(y, now.getMonth() + 1, 0).getDate();
        start = `${y}-${m}-01`;
        end = `${y}-${m}-${String(lastDay).padStart(2, '0')}`;
    } else if (preset === 'days30') {
        const endDt = maxDate ? new Date(maxDate) : new Date();
        const startDt = new Date(endDt.getTime() - (29 * 24 * 60 * 60 * 1000));
        start = startDt.toISOString().split('T')[0];
        end = endDt.toISOString().split('T')[0];
    }

    if (dateStartEl) dateStartEl.value = start;
    if (dateEndEl) dateEndEl.value = end;
    applyFilters();
}

function initFallbackCalendar(minDate, maxDate) {
    const dateStartEl = document.getElementById('dateStart');
    const dateEndEl = document.getElementById('dateEnd');
    if (dateStartEl) {
        dateStartEl.type = 'date';
        dateStartEl.value = minDate || '2025-10-01';
        dateStartEl.addEventListener('click', function() { if (this.showPicker) this.showPicker(); });
    }
    if (dateEndEl) {
        dateEndEl.type = 'date';
        dateEndEl.value = maxDate || '2026-10-17';
        dateEndEl.addEventListener('click', function() { if (this.showPicker) this.showPicker(); });
    }
}

function populateSelect(id, options) {
    const select = document.getElementById(id);
    if (!select) return;
    const firstOption = select.options[0];
    const firstText = firstOption ? firstOption.textContent : 'All';
    const firstVal = firstOption ? firstOption.value : 'all';
    select.innerHTML = `<option value="${firstVal}">${firstText}</option>`;
    options.filter(Boolean).sort().forEach(opt => {
        const el = document.createElement('option');
        el.value = opt;
        el.textContent = opt;
        select.appendChild(el);
    });
}

function applyFilters() {
    if (activeDatasetTab === 'migrant') {
        switchDatasetTab('main');
    }
    const start = document.getElementById('dateStart') ? document.getElementById('dateStart').value : '';
    const end = document.getElementById('dateEnd') ? document.getElementById('dateEnd').value : '';
    const opd = document.getElementById('opdFilter') ? document.getElementById('opdFilter').value : 'all';
    const nation = document.getElementById('nationFilter') ? document.getElementById('nationFilter').value : 'all';
    const risk = document.getElementById('riskGroupFilter') ? document.getElementById('riskGroupFilter').value : 'all';

    // กรองข้อมูลรายงานทุกตัวจาก DATE_REGIS (d.date)
    filteredData = rawData.filter(d => {
        let match = true;
        if (start && (!d.date || d.date === '-' || d.date < start)) match = false;
        if (end && (!d.date || d.date === '-' || d.date > end)) match = false;
        if (opd !== 'all' && d.opd !== opd) match = false;
        if (nation !== 'all' && d.nation !== nation) match = false;
        if (risk !== 'all' && d.risk_group !== risk) match = false;
        return match;
    });

    // แสดงสถานะการประมวลผลรายงาน
    const statusBadge = document.getElementById('filterResultBadge');
    if (statusBadge) {
        if (start || end || opd !== 'all' || nation !== 'all' || risk !== 'all') {
            statusBadge.style.display = 'flex';
            let dateText = '';
            if (start && end) dateText = `ช่วงวันที่: <strong>${start}</strong> ถึง <strong>${end}</strong>`;
            else if (start) dateText = `ตั้งแต่วันที่: <strong>${start}</strong> เป็นต้นไป`;
            else if (end) dateText = `ถึงวันที่: <strong>${end}</strong>`;
            
            statusBadge.innerHTML = `
                <div>
                    <strong>📊 ผลการประมวลรายงาน:</strong> กรองข้อมูลจาก <code>DATE_REGIS</code> พบ <strong>${filteredData.length.toLocaleString()}</strong> คน (จากทั้งหมด ${rawData.length.toLocaleString()} คน) ${dateText ? ` | ${dateText}` : ''}
                </div>
                <button id="btnClearFilterBadge" style="background: rgba(255,255,255,0.12); border: 1px solid rgba(255,255,255,0.25); color: #fff; padding: 5px 12px; border-radius: 6px; cursor: pointer; font-size: 13px; font-weight: 500;">🔄 ล้างตัวกรองทั้งหมด</button>
            `;
            const btnClearBadge = document.getElementById('btnClearFilterBadge');
            if (btnClearBadge) btnClearBadge.addEventListener('click', resetFilters);
        } else {
            statusBadge.style.display = 'none';
        }
    }

    applySearch(); 
}

function resetFilters() {
    const start = document.getElementById('dateStart');
    if (start) start.value = '';
    const end = document.getElementById('dateEnd');
    if (end) end.value = '';
    const opd = document.getElementById('opdFilter');
    if (opd) opd.value = 'all';
    const nation = document.getElementById('nationFilter');
    if (nation) nation.value = 'all';
    const risk = document.getElementById('riskGroupFilter');
    if (risk) risk.value = 'all';
    const search = document.getElementById('searchInput');
    if (search) search.value = '';

    const statusBadge = document.getElementById('filterResultBadge');
    if (statusBadge) {
        statusBadge.style.display = 'none';
    }

    // รีเซ็ตช่วงวันที่กลับไปค่าเริ่มต้นและปุ่มลัด
    const validDates = rawData
        .map(d => d.date)
        .filter(dt => dt && dt !== '-' && /^\d{4}-\d{2}-\d{2}$/.test(dt))
        .sort();
    const minDate = validDates.length > 0 ? validDates[0] : '';
    const maxDate = validDates.length > 0 ? validDates[validDates.length - 1] : '';

    if (start) start.value = minDate;
    if (end) end.value = maxDate;

    document.querySelectorAll('.preset-chip').forEach(c => {
        if (c.getAttribute('data-preset') === 'all') c.classList.add('active');
        else c.classList.remove('active');
    });

    filteredData = [...rawData];
    updateDashboard();
}

function applySearch() {
    const searchInput = document.getElementById('searchInput');
    const term = searchInput ? searchInput.value.toLowerCase().trim() : '';
    if (term) {
        filteredData = filteredData.filter(d => 
            d.id.toLowerCase().includes(term) ||
            (d.name && d.name.toLowerCase().includes(term)) ||
            d.addr.toLowerCase().includes(term) ||
            d.nation.toLowerCase().includes(term) ||
            d.opd.toLowerCase().includes(term) ||
            (d.amp && d.amp.toLowerCase().includes(term)) ||
            (d.ampRaw && d.ampRaw.toLowerCase().includes(term))
        );
    }
    updateDashboard();
}

function updateDashboard() {
    updateSummaryCards();
    updateOpdSummaryChart();
    updateOpdSummaryTable();
    updateOpdDetailChart();
    updateOpdDetailTable();
    updateGroupAgeChart();
    updateGroupAgeTable();
    updateRiskGroupChart();
    updateRiskGroupDetailTable();
    updateRiskTypeChart();
    updateRiskTypeDetailTable();
    updateAmpurChart();
    updateAmpurDetailTable();
    updateTable();
    try {
        updateCharts();
        updateRxResultTable();
        updateCategoryTable('nation', 'nationTableBody', 'nationTableFoot');
        updateCategoryTable('b24_result', 'b24ResultTableBody', 'b24ResultTableFoot');
        updateCategoryTable('summary', 'summaryTableBody', 'summaryTableFoot');
        updateCategoryTable('regis_type', 'regisTypeTableBody', 'regisTypeTableFoot');
        updateCategoryTable('classify', 'classifyTableBody', 'classifyTableFoot');
        updateCategoryTable('afb_result', 'occNameTableBody', 'occNameTableFoot');
        updateBmiChart();
        updateBmiTable();
    } catch (err) {
        console.error("Chart Error:", err);
    }
}

function updateOpdSummaryChart() {
    const canvas = document.getElementById('opdSummaryChart');
    if (!canvas) return;

    const total = filteredData.length;
    let opdCount = 0;
    let ipdCount = 0;
    let unkCount = 0;

    filteredData.forEach(d => {
        if (d.opd.startsWith('OPD')) opdCount++;
        else if (d.opd.startsWith('IPD')) ipdCount++;
        else unkCount++;
    });

    const opdPct = total > 0 ? ((opdCount / total) * 100).toFixed(1) : '0.0';
    const ipdPct = total > 0 ? ((ipdCount / total) * 100).toFixed(1) : '0.0';
    const unkPct = total > 0 ? ((unkCount / total) * 100).toFixed(1) : '0.0';

    const labels = [
        `OPD ผู้ป่วยนอก (${opdPct}%)`,
        `IPD ผู้ป่วยใน (${ipdPct}%)`,
        `ไม่ระบุ OPD/IPD (${unkPct}%)`
    ];

    const data = {
        labels: labels,
        datasets: [{
            label: 'จำนวนผู้ป่วย (คน)',
            data: [opdCount, ipdCount, unkCount],
            backgroundColor: [
                'rgba(16, 185, 129, 0.85)', // Green for OPD
                'rgba(245, 158, 11, 0.85)', // Orange for IPD
                'rgba(100, 116, 139, 0.85)' // Slate for Unknown
            ],
            borderColor: [
                '#10b981',
                '#f59e0b',
                '#64748b'
            ],
            borderWidth: 1.5,
            borderRadius: 8,
            maxBarThickness: 65
        }]
    };

    const options = {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: {
                display: false
            },
            tooltip: {
                backgroundColor: 'rgba(15, 23, 42, 0.95)',
                titleFont: { size: 13, weight: '600' },
                bodyFont: { size: 12.5 },
                padding: 12,
                borderColor: 'rgba(51, 65, 85, 0.8)',
                borderWidth: 1,
                callbacks: {
                    title: function(items) {
                        const idx = items[0].dataIndex;
                        const fullNames = [
                            'OPD (รวมทุกแผนกผู้ป่วยนอก)',
                            'IPD (รวมทุกแผนกผู้ป่วยใน)',
                            'ไม่ระบุ OPD / IPD (มีเฉพาะบ้านเลขที่/หมู่)'
                        ];
                        return fullNames[idx] || items[0].label;
                    },
                    label: function(context) {
                        const count = context.raw || 0;
                        const pct = total > 0 ? ((count / total) * 100).toFixed(2) : '0.00';
                        return ` จำนวนผู้ป่วย: ${count.toLocaleString()} คน (${pct}%)`;
                    }
                }
            }
        },
        scales: {
            x: {
                grid: { display: false },
                ticks: {
                    color: '#e2e8f0',
                    font: { size: 12.5, weight: '600' }
                }
            },
            y: {
                grid: { color: 'rgba(51, 65, 85, 0.35)' },
                ticks: {
                    color: '#94a3b8',
                    font: { size: 11.5 },
                    callback: function(value) { return value.toLocaleString() + ' คน'; }
                }
            }
        }
    };

    createOrUpdateChart('opdSummaryChart', 'doughnut', {
        labels: labels,
        datasets: [{
            data: [opdCount, ipdCount, unkCount],
            backgroundColor: [
                '#10b981', // Emerald for OPD
                '#f59e0b', // Amber for IPD
                '#64748b'  // Slate for Unknown
            ],
            borderWidth: 0,
            hoverOffset: 6
        }]
    }, {
        responsive: true,
        maintainAspectRatio: false,
        cutout: '62%',
        plugins: {
            legend: {
                display: true,
                position: 'bottom',
                labels: {
                    padding: 12,
                    font: { size: 11.5, weight: '500' },
                    color: '#cbd5e1'
                }
            },
            tooltip: {
                backgroundColor: 'rgba(15, 23, 42, 0.95)',
                titleFont: { size: 12.5, weight: '600' },
                bodyFont: { size: 12 },
                padding: 10,
                borderColor: 'rgba(51, 65, 85, 0.8)',
                borderWidth: 1,
                callbacks: {
                    title: function(items) {
                        const idx = items[0].dataIndex;
                        const fullNames = [
                            'OPD (ผู้ป่วยนอก)',
                            'IPD (ผู้ป่วยใน)',
                            'ไม่ระบุ OPD / IPD'
                        ];
                        return fullNames[idx] || items[0].label;
                    },
                    label: function(context) {
                        const count = context.raw || 0;
                        const pct = total > 0 ? ((count / total) * 100).toFixed(1) : '0.0';
                        return ` จำนวนผู้ป่วย: ${count.toLocaleString()} คน (${pct}%)`;
                    }
                }
            }
        }
    });
}

function updateOpdSummaryTable() {
    const tbody = document.getElementById('opdSummaryTableBody');
    const tfoot = document.getElementById('opdSummaryTableFoot');
    if (!tbody) return;

    const total = filteredData.length;
    if (total === 0) {
        tbody.innerHTML = '<tr><td colspan="4" style="text-align:center; padding: 20px;">ไม่พบข้อมูลที่ตรงกับเงื่อนไข</td></tr>';
        if (tfoot) tfoot.innerHTML = '';
        return;
    }

    let opdCount = 0;
    let ipdCount = 0;
    let unkCount = 0;

    filteredData.forEach(d => {
        if (d.opd.startsWith('OPD')) opdCount++;
        else if (d.opd.startsWith('IPD')) ipdCount++;
        else unkCount++;
    });

    const opdPct = total > 0 ? ((opdCount / total) * 100).toFixed(2) : '0.00';
    const ipdPct = total > 0 ? ((ipdCount / total) * 100).toFixed(2) : '0.00';
    const unkPct = total > 0 ? ((unkCount / total) * 100).toFixed(2) : '0.00';

    tbody.innerHTML = `
        <tr>
            <td><span class="opd-dot green"></span> <strong>OPD</strong></td>
            <td>OPD (รวมทุกแผนกผู้ป่วยนอก)</td>
            <td style="text-align: right; font-weight: 600;">${opdCount.toLocaleString()}</td>
            <td style="text-align: right; font-weight: 600; color: #10b981;">${opdPct}%</td>
        </tr>
        <tr>
            <td><span class="opd-dot orange"></span> <strong>IPD</strong></td>
            <td>IPD (รวมทุกแผนกผู้ป่วยใน)</td>
            <td style="text-align: right; font-weight: 600;">${ipdCount.toLocaleString()}</td>
            <td style="text-align: right; font-weight: 600; color: #f59e0b;">${ipdPct}%</td>
        </tr>
        <tr>
            <td><span class="opd-dot grey"></span> <strong>ไม่ระบุ</strong></td>
            <td>ไม่ระบุ OPD / IPD (มีเฉพาะบ้านเลขที่/หมู่)</td>
            <td style="text-align: right; font-weight: 600;">${unkCount.toLocaleString()}</td>
            <td style="text-align: right; font-weight: 600; color: #94a3b8;">${unkPct}%</td>
        </tr>
    `;

    if (tfoot) {
        tfoot.innerHTML = `
            <tr>
                <td><strong>รวม</strong></td>
                <td><strong>รวมผู้ป่วยทั้งหมด</strong></td>
                <td style="text-align: right; font-weight: 700;">${total.toLocaleString()}</td>
                <td style="text-align: right; font-weight: 700; color: #3b82f6;">100.0%</td>
            </tr>
        `;
    }
}

function updateOpdDetailTable() {
    const tbody = document.getElementById('opdDetailTableBody');
    const tfoot = document.getElementById('opdDetailTableFoot');
    if (!tbody) return;

    const specificDepts = filteredData.filter(d => d.opd && d.opd !== 'ไม่ระบุ OPD');
    if (specificDepts.length === 0) {
        tbody.innerHTML = '<tr><td colspan="4" style="text-align:center; padding: 20px;">ไม่พบข้อมูลแผนก OPD/IPD</td></tr>';
        if (tfoot) tfoot.innerHTML = '';
        return;
    }

    const deptCounts = {};
    specificDepts.forEach(d => {
        deptCounts[d.opd] = (deptCounts[d.opd] || 0) + 1;
    });

    const sortedDepts = Object.keys(deptCounts).sort((a, b) => deptCounts[b] - deptCounts[a]);
    const grandTotal = specificDepts.length;

    let html = '';

    sortedDepts.forEach((dept, index) => {
        const count = deptCounts[dept];
        const pct = grandTotal > 0 ? ((count / grandTotal) * 100).toFixed(2) : '0.00';
        const dotClass = dept.startsWith('IPD') ? 'orange' : 'green';

        html += `
            <tr>
                <td style="text-align: center; color: var(--text-muted); font-weight: 500;">${index + 1}</td>
                <td><span class="opd-dot ${dotClass}"></span> <strong>${dept}</strong></td>
                <td style="text-align: right; font-weight: 600;">${count.toLocaleString()}</td>
                <td style="text-align: right; font-weight: 600; color: #10b981;">${pct}%</td>
            </tr>
        `;
    });

    tbody.innerHTML = html;

    if (tfoot) {
        tfoot.innerHTML = `
            <tr>
                <td style="text-align: center;"><strong>รวม</strong></td>
                <td><strong>รวมกลุ่ม OPD / IPD ทั้งหมด</strong></td>
                <td style="text-align: right; font-weight: 700; color: #10b981;">${grandTotal.toLocaleString()} คน</td>
                <td style="text-align: right; font-weight: 700; color: #10b981;">100.0%</td>
            </tr>
        `;
    }
}

function updateRiskGroupDetailTable() {
    const tbody = document.getElementById('riskGroupDetailTableBody');
    const tfoot = document.getElementById('riskGroupDetailTableFoot');
    if (!tbody) return;

    if (filteredData.length === 0) {
        tbody.innerHTML = '<tr><td colspan="4" style="text-align:center; padding: 20px;">ไม่พบข้อมูลกลุ่มเสี่ยง</td></tr>';
        if (tfoot) tfoot.innerHTML = '';
        return;
    }

    const counts = {};
    filteredData.forEach(d => {
        const group = d.risk_group || 'ไม่ระบุกลุ่มเสี่ยง';
        counts[group] = (counts[group] || 0) + 1;
    });

    const sortedGroups = Object.keys(counts).sort((a, b) => counts[b] - counts[a]);
    const grandTotal = filteredData.length;

    let html = '';

    sortedGroups.forEach((group, index) => {
        const count = counts[group];
        const pct = grandTotal > 0 ? ((count / grandTotal) * 100).toFixed(2) : '0.00';

        let dotClass = 'grey';
        if (group.includes('เสี่ยง') || group.includes('High')) dotClass = 'orange';
        else if (group.includes('ไม่มี') || group.includes('Low')) dotClass = 'green';

        html += `
            <tr>
                <td style="text-align: center; color: var(--text-muted); font-weight: 500;">${index + 1}</td>
                <td><span class="opd-dot ${dotClass}"></span> <strong>${group}</strong></td>
                <td style="text-align: right; font-weight: 600;">${count.toLocaleString()}</td>
                <td style="text-align: right; font-weight: 600; color: #3b82f6;">${pct}%</td>
            </tr>
        `;
    });

    tbody.innerHTML = html;

    if (tfoot) {
        tfoot.innerHTML = `
            <tr>
                <td style="text-align: center;"><strong>รวม</strong></td>
                <td><strong>รวมกลุ่มเสี่ยงทั้งหมด</strong></td>
                <td style="text-align: right; font-weight: 700; color: #3b82f6;">${grandTotal.toLocaleString()} คน</td>
                <td style="text-align: right; font-weight: 700; color: #3b82f6;">100.0%</td>
            </tr>
        `;
    }
}

function updateRiskTypeDetailTable() {
    const tbody = document.getElementById('riskTypeDetailTableBody');
    const tfoot = document.getElementById('riskTypeDetailTableFoot');
    if (!tbody) return;

    if (filteredData.length === 0) {
        tbody.innerHTML = '<tr><td colspan="4" style="text-align:center; padding: 20px;">ไม่พบข้อมูลปัจจัย/ประเภทความเสี่ยง</td></tr>';
        if (tfoot) tfoot.innerHTML = '';
        return;
    }

    const counts = {};
    filteredData.forEach(d => {
        const type = d.risk_type || 'ไม่ระบุประเภทความเสี่ยง';
        counts[type] = (counts[type] || 0) + 1;
    });

    const sortedTypes = Object.keys(counts).sort((a, b) => counts[b] - counts[a]);
    const grandTotal = filteredData.length;

    let html = '';

    sortedTypes.forEach((type, index) => {
        const count = counts[type];
        const pct = grandTotal > 0 ? ((count / grandTotal) * 100).toFixed(2) : '0.00';

        let dotClass = 'purple';
        if (type.includes('ไม่มี')) dotClass = 'green';

        html += `
            <tr>
                <td style="text-align: center; color: var(--text-muted); font-weight: 500;">${index + 1}</td>
                <td><span class="opd-dot ${dotClass}"></span> <strong>${type}</strong></td>
                <td style="text-align: right; font-weight: 600;">${count.toLocaleString()}</td>
                <td style="text-align: right; font-weight: 600; color: #8b5cf6;">${pct}%</td>
            </tr>
        `;
    });

    tbody.innerHTML = html;

    if (tfoot) {
        tfoot.innerHTML = `
            <tr>
                <td style="text-align: center;"><strong>รวม</strong></td>
                <td><strong>รวมปัจจัย/ประเภทความเสี่ยงทั้งหมด</strong></td>
                <td style="text-align: right; font-weight: 700; color: #8b5cf6;">${grandTotal.toLocaleString()} คน</td>
                <td style="text-align: right; font-weight: 700; color: #8b5cf6;">100.0%</td>
            </tr>
        `;
    }
}

function updateAmpurDetailTable() {
    const tbody = document.getElementById('ampurDetailTableBody');
    const tfoot = document.getElementById('ampurDetailTableFoot');
    if (!tbody) return;

    const total = filteredData.length;
    if (total === 0) {
        tbody.innerHTML = '<tr><td colspan="4" style="text-align:center; padding: 20px;">ไม่พบข้อมูลเขตพื้นที่</td></tr>';
        if (tfoot) tfoot.innerHTML = '';
        return;
    }

    let inDistrictCount = 0;
    let outDistrictCount = 0;
    const outDistrictBreakdown = {};

    filteredData.forEach(d => {
        const raw = (d.ampRaw || '').trim();
        if (raw === 'เมืองเชียงราย' || raw.includes('เมืองเชียงราย')) {
            inDistrictCount++;
        } else {
            outDistrictCount++;
            const subName = raw && raw !== '-' ? raw : 'ไม่ระบุ';
            outDistrictBreakdown[subName] = (outDistrictBreakdown[subName] || 0) + 1;
        }
    });

    const inPct = total > 0 ? ((inDistrictCount / total) * 100).toFixed(2) : '0.00';
    const outPct = total > 0 ? ((outDistrictCount / total) * 100).toFixed(2) : '0.00';

    let html = '';
    // รายการที่ 1: ในเขตอำเภอเมืองเชียงราย
    html += `
        <tr>
            <td style="text-align: center; color: var(--text-muted); font-weight: 500;">1</td>
            <td><span class="opd-dot green"></span> <strong>ในเขตอำเภอเมืองเชียงราย</strong></td>
            <td style="text-align: right; font-weight: 600;">${inDistrictCount.toLocaleString()}</td>
            <td style="text-align: right; font-weight: 600; color: #10b981;">${inPct}%</td>
        </tr>
    `;

    // รายการที่ 2: นอกเขต (ยอดรวม)
    html += `
        <tr>
            <td style="text-align: center; color: var(--text-muted); font-weight: 500;">2</td>
            <td><span class="opd-dot orange"></span> <strong>นอกเขต</strong></td>
            <td style="text-align: right; font-weight: 600;">${outDistrictCount.toLocaleString()}</td>
            <td style="text-align: right; font-weight: 600; color: #f59e0b;">${outPct}%</td>
        </tr>
    `;

    // รายการอำเภอย่อยของนอกเขต เพื่อให้เลื่อนดูได้
    const sortedOut = Object.keys(outDistrictBreakdown).sort((a, b) => outDistrictBreakdown[b] - outDistrictBreakdown[a]);
    sortedOut.forEach((sub, idx) => {
        const cnt = outDistrictBreakdown[sub];
        const pct = total > 0 ? ((cnt / total) * 100).toFixed(2) : '0.00';
        html += `
            <tr style="opacity: 0.9; font-size: 0.95em;">
                <td style="text-align: center; color: var(--text-muted);">${idx + 3}</td>
                <td style="padding-left: 28px;"><span class="opd-dot grey"></span> นอกเขต (${sub})</td>
                <td style="text-align: right;">${cnt.toLocaleString()}</td>
                <td style="text-align: right; color: var(--text-muted);">${pct}%</td>
            </tr>
        `;
    });

    tbody.innerHTML = html;

    if (tfoot) {
        tfoot.innerHTML = `
            <tr>
                <td style="text-align: center;"><strong>รวม</strong></td>
                <td><strong>รวมผู้ป่วยทุกเขตพื้นที่</strong></td>
                <td style="text-align: right; font-weight: 700; color: #3b82f6;">${total.toLocaleString()}</td>
                <td style="text-align: right; font-weight: 700; color: #3b82f6;">100.0%</td>
            </tr>
        `;
    }
}

function updateSummaryCards() {
    const badgeMain = document.getElementById('badgeCountMain');
    if (badgeMain) badgeMain.textContent = rawData.length.toLocaleString();

    const badgeMig = document.getElementById('badgeCountMigrant');
    if (badgeMig) badgeMig.textContent = migrantRawData.length.toLocaleString();

    const totalEl = document.getElementById('totalPatients');
    const labelEl = document.querySelector('.total-card-label');

    if (activeDatasetTab === 'migrant') {
        if (labelEl) labelEl.textContent = 'ผู้ป่วยต่างด้าว (TB_Migrant)';
        if (totalEl) totalEl.textContent = migrantFilteredData.length.toLocaleString();
    } else {
        if (labelEl) labelEl.textContent = 'ผู้ป่วยหลักทั้งหมด (Data)';
        if (totalEl) totalEl.textContent = filteredData.length.toLocaleString();
    }
}

// Bar chart for OPD Detail
function updateOpdDetailChart() {
    const specificDepts = filteredData.filter(d => d.opd && d.opd !== 'ไม่ระบุ OPD');
    const deptCounts = {};
    specificDepts.forEach(d => { deptCounts[d.opd] = (deptCounts[d.opd] || 0) + 1; });
    const sorted = Object.keys(deptCounts).sort((a,b) => deptCounts[b]-deptCounts[a]).slice(0, 8);
    const total = filteredData.length;
    const colors = sorted.map(k => k.startsWith('IPD') ? 'rgba(245,158,11,0.85)' : 'rgba(16,185,129,0.85)');
    createOrUpdateChart('opdDetailChart', 'bar', {
        labels: sorted.map(k => { const pct = total > 0 ? ((deptCounts[k]/total)*100).toFixed(1) : 0; return `${k} (${pct}%)`; }),
        datasets: [{ label: 'ผู้ป่วย (คน)', data: sorted.map(k => deptCounts[k]), backgroundColor: colors, borderRadius: 6, maxBarThickness: 55 }]
    }, { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false }, tooltip: { callbacks: { label: ctx => ` ${ctx.raw.toLocaleString()} คน (${total>0?((ctx.raw/total)*100).toFixed(1):0}%)` } } }, scales: { x: { grid: { display: false }, ticks: { color: '#e2e8f0', font: { size: 11 }, maxRotation: 30, minRotation: 0 } }, y: { grid: { color: 'rgba(51,65,85,0.35)' }, ticks: { color: '#94a3b8', callback: v => v.toLocaleString()+' คน' } } } });
}

// Bar chart for Group Age (GROUP_AGE_Y / AGE_Y grouped cleanly)
const AGE_GROUP_ORDER = ['0_14', '15_24', '25_34', '35_44', '45_54', '55_64', '65_74', '75_PLUS', 'ไม่ระบุ'];
const AGE_GROUP_LABELS = {
    '0_14': '0–14 ปี',
    '15_24': '15–24 ปี',
    '25_34': '25–34 ปี',
    '35_44': '35–44 ปี',
    '45_54': '45–54 ปี',
    '55_64': '55–64 ปี',
    '65_74': '65–74 ปี',
    '75_PLUS': '75 ปีขึ้นไป',
    'ไม่ระบุ': 'ไม่ระบุ'
};

function normalizeAgeGroupKey(rawVal) {
    const s = String(rawVal === null || rawVal === undefined ? '' : rawVal).trim();
    if (!s || s === '-' || s.toLowerCase() === 'null' || s.toLowerCase() === 'undefined') return 'ไม่ระบุ';
    const upper = s.toUpperCase();
    if (upper === 'L_4' || upper === '0_4' || upper === '5_14' || upper === '0_14') return '0_14';
    if (upper === '15_24') return '15_24';
    if (upper === '25_34') return '25_34';
    if (upper === '35_44') return '35_44';
    if (upper === '45_54') return '45_54';
    if (upper === '55_59' || upper === '60_64' || upper === '55_64') return '55_64';
    if (upper === '65_74') return '65_74';
    if (upper === '65_M' || upper === '75_PLUS' || upper === '75_M') return '75_PLUS';

    const m = s.match(/^(\d{1,3})/);
    if (m) {
        const age = parseInt(m[1], 10);
        if (!isNaN(age) && age >= 0 && age <= 130) {
            if (age <= 14) return '0_14';
            if (age <= 24) return '15_24';
            if (age <= 34) return '25_34';
            if (age <= 44) return '35_44';
            if (age <= 54) return '45_54';
            if (age <= 64) return '55_64';
            if (age <= 74) return '65_74';
            return '75_PLUS';
        }
    }
    return s;
}

function updateGroupAgeChart() {
    const canvas = document.getElementById('groupAgeChart');
    if (!canvas) return;

    const counts = {};
    filteredData.forEach(d => {
        const key = normalizeAgeGroupKey(d.group_age_y);
        counts[key] = (counts[key] || 0) + 1;
    });

    const total = filteredData.length;
    const sortedKeys = AGE_GROUP_ORDER.filter(k => (counts[k] || 0) > 0);
    Object.keys(counts).forEach(k => {
        if (!sortedKeys.includes(k)) sortedKeys.push(k);
    });

    const agePalette = [
        '#38bdf8', '#0ea5e9', '#10b981', '#22c55e',
        '#f59e0b', '#f97316', '#8b5cf6', '#ec4899', '#64748b'
    ];

    const labels = sortedKeys.map(k => AGE_GROUP_LABELS[k] || k);

    createOrUpdateChart('groupAgeChart', 'bar', {
        labels: labels,
        datasets: [{
            label: 'ผู้ป่วย (คน)',
            data: sortedKeys.map(k => counts[k]),
            backgroundColor: sortedKeys.map((k, i) => k === 'ไม่ระบุ' ? '#64748b' : agePalette[i % agePalette.length]),
            borderRadius: 6,
            maxBarThickness: 48
        }]
    }, {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { display: false },
            tooltip: {
                callbacks: {
                    title: function(items) {
                        const k = sortedKeys[items[0].dataIndex];
                        return `ช่วงอายุ ${AGE_GROUP_LABELS[k] || k}`;
                    },
                    label: function(ctx) {
                        const count = ctx.raw || 0;
                        const pct = total > 0 ? ((count / total) * 100).toFixed(1) : '0.0';
                        return ` จำนวน: ${count.toLocaleString()} คน (${pct}%)`;
                    }
                }
            }
        },
        scales: {
            x: {
                grid: { display: false },
                ticks: { color: '#e2e8f0', font: { size: 11, weight: '500' }, maxRotation: 25, minRotation: 0 }
            },
            y: {
                beginAtZero: true,
                grid: { color: 'rgba(51, 65, 85, 0.35)' },
                ticks: { color: '#94a3b8', callback: v => v.toLocaleString() + ' คน' }
            }
        }
    });
}

function updateGroupAgeTable() {
    const tbody = document.getElementById('groupAgeTableBody');
    const tfoot = document.getElementById('groupAgeTableFoot');
    if (!tbody) return;

    const counts = {};
    filteredData.forEach(d => {
        const key = normalizeAgeGroupKey(d.group_age_y);
        counts[key] = (counts[key] || 0) + 1;
    });

    const total = filteredData.length;
    if (total === 0) {
        tbody.innerHTML = '<tr><td colspan="4" style="text-align:center;padding:20px;">ไม่พบข้อมูล</td></tr>';
        if (tfoot) tfoot.innerHTML = '';
        return;
    }

    const sortedKeys = AGE_GROUP_ORDER.filter(k => (counts[k] || 0) > 0);
    Object.keys(counts).forEach(k => {
        if (!sortedKeys.includes(k)) sortedKeys.push(k);
    });

    const agePalette = [
        '#38bdf8', '#0ea5e9', '#10b981', '#22c55e',
        '#f59e0b', '#f97316', '#8b5cf6', '#ec4899', '#64748b'
    ];

    let html = '';
    sortedKeys.forEach((key, idx) => {
        const count = counts[key];
        const pct = total > 0 ? ((count / total) * 100).toFixed(1) : '0.0';
        const displayName = AGE_GROUP_LABELS[key] || key;
        const color = key === 'ไม่ระบุ' ? '#64748b' : agePalette[idx % agePalette.length];

        html += `<tr>
            <td style="text-align:center;color:var(--text-muted);font-weight:500;">${idx + 1}</td>
            <td><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:${color};margin-right:7px;"></span><strong>${displayName}</strong></td>
            <td style="text-align:right;font-weight:600;">${count.toLocaleString()}</td>
            <td style="text-align:right;font-weight:600;color:${color};">${pct}%</td>
        </tr>`;
    });

    tbody.innerHTML = html;
    if (tfoot) {
        tfoot.innerHTML = `<tr><td style="text-align:center;"><strong>รวม</strong></td><td><strong>รวมทั้งหมด</strong></td><td style="text-align:right;font-weight:700;">${total.toLocaleString()} คน</td><td style="text-align:right;font-weight:700;color:#3b82f6;">100.0%</td></tr>`;
    }
}

// Bar chart for Risk Group
function updateRiskGroupChart() {
    const counts = {};
    filteredData.forEach(d => { const g = d.risk_group || 'ไม่ระบุ'; counts[g] = (counts[g]||0)+1; });
    const sorted = Object.keys(counts).sort((a,b) => counts[b]-counts[a]);
    const total = filteredData.length;
    const palette = ['#3b82f6','#f59e0b','#ef4444','#10b981','#8b5cf6','#64748b'];
    createOrUpdateChart('riskGroupChart', 'bar', {
        labels: sorted.map((k,i) => { const pct = total>0?((counts[k]/total)*100).toFixed(1):0; return `${k} (${pct}%)`; }),
        datasets: [{ label: 'ผู้ป่วย (คน)', data: sorted.map(k=>counts[k]), backgroundColor: sorted.map((_,i)=>palette[i%palette.length]), borderRadius: 6, maxBarThickness: 55 }]
    }, { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false }, tooltip: { callbacks: { label: ctx => ` ${ctx.raw.toLocaleString()} คน (${total>0?((ctx.raw/total)*100).toFixed(1):0}%)` } } }, scales: { x: { grid: { display: false }, ticks: { color: '#e2e8f0', font: { size: 11 }, maxRotation: 30, minRotation: 0 } }, y: { grid: { color: 'rgba(51,65,85,0.35)' }, ticks: { color: '#94a3b8', callback: v => v.toLocaleString()+' คน' } } } });
}

// Bar chart for Risk Type
function updateRiskTypeChart() {
    const counts = {};
    filteredData.forEach(d => { const t = d.risk_type || 'ไม่ระบุ'; counts[t] = (counts[t]||0)+1; });
    const sorted = Object.keys(counts).sort((a,b) => counts[b]-counts[a]);
    const total = filteredData.length;
    const palette = ['#8b5cf6','#3b82f6','#10b981','#f59e0b','#ec4899','#64748b'];
    createOrUpdateChart('riskTypeChart', 'bar', {
        labels: sorted.map(k => { const pct = total>0?((counts[k]/total)*100).toFixed(1):0; return `${k} (${pct}%)`; }),
        datasets: [{ label: 'ผู้ป่วย (คน)', data: sorted.map(k=>counts[k]), backgroundColor: sorted.map((_,i)=>palette[i%palette.length]), borderRadius: 6, maxBarThickness: 55 }]
    }, { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false }, tooltip: { callbacks: { label: ctx => ` ${ctx.raw.toLocaleString()} คน (${total>0?((ctx.raw/total)*100).toFixed(1):0}%)` } } }, scales: { x: { grid: { display: false }, ticks: { color: '#e2e8f0', font: { size: 11 }, maxRotation: 30, minRotation: 0 } }, y: { grid: { color: 'rgba(51,65,85,0.35)' }, ticks: { color: '#94a3b8', callback: v => v.toLocaleString()+' คน' } } } });
}

// Donut chart for Ampur (in/out district)
function updateAmpurChart() {
    const total = filteredData.length;
    let inCount = 0, outCount = 0;
    filteredData.forEach(d => {
        const raw = (d.ampRaw || '').trim();
        if (raw === 'เมืองเชียงราย' || raw.includes('เมืองเชียงราย')) inCount++;
        else outCount++;
    });
    const inPct = total > 0 ? ((inCount/total)*100).toFixed(1) : 0;
    const outPct = total > 0 ? ((outCount/total)*100).toFixed(1) : 0;
    createOrUpdateChart('ampurChart', 'doughnut', {
        labels: [
            `ในเขตอำเภอเมืองเชียงราย (${inPct}%)`,
            `นอกเขต (${outPct}%)`
        ],
        datasets: [{
            data: [inCount, outCount],
            backgroundColor: ['#10b981', '#f59e0b'],
            borderWidth: 0,
            hoverOffset: 6
        }]
    }, {
        responsive: true,
        maintainAspectRatio: false,
        cutout: '62%',
        plugins: {
            legend: {
                display: true,
                position: 'bottom',
                labels: {
                    padding: 12,
                    font: { size: 11.5, weight: '500' },
                    color: '#cbd5e1'
                }
            },
            tooltip: {
                callbacks: {
                    label: ctx => ` จำนวน: ${ctx.raw.toLocaleString()} คน (${total > 0 ? ((ctx.raw/total)*100).toFixed(1) : 0}%)`
                }
            }
        }
    });
}

// Generic category table renderer
function updateCategoryTable(fieldKey, tbodyId, tfootId) {
    const tbody = document.getElementById(tbodyId);
    const tfoot = document.getElementById(tfootId);
    if (!tbody) return;
    const counts = {};
    filteredData.forEach(d => {
        let val = (d[fieldKey] || '').trim();
        if (!val || val === '-' || val === 'null' || val === 'undefined') val = 'ไม่ระบุ';
        counts[val] = (counts[val] || 0) + 1;
    });
    const total = filteredData.length;
    if (total === 0) {
        tbody.innerHTML = '<tr><td colspan="4" style="text-align:center;padding:20px;">ไม่พบข้อมูล</td></tr>';
        if (tfoot) tfoot.innerHTML = '';
        return;
    }
    const sorted = Object.keys(counts).sort((a,b) => counts[b]-counts[a]);
    const palette = ['#3b82f6','#10b981','#f59e0b','#ef4444','#8b5cf6','#06b6d4','#ec4899','#64748b'];
    let html = '';
    sorted.forEach((key, idx) => {
        const count = counts[key];
        const pct = total > 0 ? ((count/total)*100).toFixed(2) : '0.00';
        const dotColor = palette[idx % palette.length];
        html += `<tr>
            <td style="text-align:center;color:var(--text-muted);font-weight:500;">${idx+1}</td>
            <td><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:${dotColor};margin-right:7px;"></span><strong>${key}</strong></td>
            <td style="text-align:right;font-weight:600;">${count.toLocaleString()}</td>
            <td style="text-align:right;font-weight:600;color:${dotColor};">${pct}%</td>
        </tr>`;
    });
    tbody.innerHTML = html;
    if (tfoot) {
        tfoot.innerHTML = `<tr><td style="text-align:center;"><strong>รวม</strong></td><td><strong>รวมทั้งหมด</strong></td><td style="text-align:right;font-weight:700;">${total.toLocaleString()} คน</td><td style="text-align:right;font-weight:700;color:#3b82f6;">100.0%</td></tr>`;
    }
}

function updateTable() {
    const tbody = document.getElementById('tableBody');
    if (!tbody) return;
    tbody.innerHTML = '';

    if (filteredData.length === 0) {
        tbody.innerHTML = '<tr><td colspan="7" style="text-align:center; padding: 20px;">ไม่พบข้อมูลที่ตรงกับเงื่อนไข</td></tr>';
        return;
    }

    filteredData.slice(0, 100).forEach(d => { 
        const tr = document.createElement('tr');
        
        let riskClass = 'low';
        if(String(d.risk_group).toLowerCase().includes('เสี่ยง')) riskClass = 'high';
        else if(d.risk_group === 'Medium') riskClass = 'medium';

        const nameTag = d.name ? `<div style="font-size:0.85em; opacity:0.75; font-weight:400;">${d.name}</div>` : '';

        tr.innerHTML = `
            <td><strong>${d.id}</strong>${nameTag}</td>
            <td>${d.date}</td>
            <td>${d.addr}</td>
            <td>${d.opd}</td>
            <td>${d.nation}</td>
            <td><span class="badge ${riskClass}">${d.risk_group}</span></td>
            <td>${d.risk_type}</td>
        `;
        tbody.appendChild(tr);
    });
}

function getCounts(key) {
    const counts = {};
    filteredData.forEach(d => counts[d[key]] = (counts[d[key]] || 0) + 1);
    return counts;
}

function createOrUpdateChart(chartId, type, data, options) {
    if (typeof Chart === 'undefined') {
        console.error("Chart.js is not loaded.");
        return;
    }
    
    // ตั้งค่าสีเริ่มต้นให้เข้ากับโทนสีของแท็บ (เขียวสบายตา vs ชมพูอ่อนตัวหนังสือคมชัด)
    if (activeDatasetTab === 'migrant') {
        Chart.defaults.color = '#3b1824';
        Chart.defaults.borderColor = '#e9bed0';
    } else {
        Chart.defaults.color = '#a7cbbd';
        Chart.defaults.borderColor = '#285948';
    }

    const canvas = document.getElementById(chartId);
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (charts[chartId]) {
        charts[chartId].destroy();
    }
    charts[chartId] = new Chart(ctx, { type, data, options });
}

function updateCharts() {
    // 1. OPD / IPD Chart
    const opdCounts = getCounts('opd');
    const sortedKeys = Object.keys(opdCounts).sort((a, b) => opdCounts[b] - opdCounts[a]);
    const bgColors = sortedKeys.map(key => {
        if (key.startsWith('IPD')) return '#f59e0b'; // Amber/Orange for IPD
        if (key.startsWith('OPD')) return '#10b981'; // Emerald/Green for OPD
        return '#64748b'; // Slate for ไม่ระบุ OPD
    });

    createOrUpdateChart('opdChart', 'bar', {
        labels: sortedKeys,
        datasets: [{
            label: 'Patients',
            data: sortedKeys.map(k => opdCounts[k]),
            backgroundColor: bgColors,
            borderRadius: 6
        }]
    }, { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } } });

    // 3. Nationality Chart (Top 5)
    const nationCounts = getCounts('nation');
    const totalNations = Object.values(nationCounts).reduce((a, b) => a + b, 0);
    const sortedNationKeys = Object.keys(nationCounts).sort((a, b) => nationCounts[b] - nationCounts[a]);
    
    let displayNationKeys = sortedNationKeys.slice(0, 5);
    let displayCounts = {};
    let otherCount = 0;

    sortedNationKeys.forEach((k, idx) => {
        if (idx < 5) {
            displayCounts[k] = nationCounts[k];
        } else {
            otherCount += nationCounts[k];
        }
    });

    if (otherCount > 0) {
        displayNationKeys.push('อื่นๆ');
        displayCounts['อื่นๆ'] = otherCount;
    }

    const nationLabels = displayNationKeys.map(k => {
        const count = displayCounts[k];
        const pct = totalNations > 0 ? ((count / totalNations) * 100).toFixed(1) : 0;
        return `${k}: ${count.toLocaleString()} คน (${pct}%)`;
    });

    createOrUpdateChart('nationChart', 'doughnut', {
        labels: nationLabels,
        datasets: [{
            data: displayNationKeys.map(k => displayCounts[k]),
            backgroundColor: ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#64748b'],
            borderWidth: 0,
            hoverOffset: 6
        }]
    }, { 
        responsive: true, 
        maintainAspectRatio: false, 
        cutout: '62%',
        plugins: { 
            legend: { 
                position: 'bottom',
                labels: {
                    padding: 12,
                    font: { size: 11.5, weight: '500' },
                    color: '#cbd5e1'
                }
            },
            tooltip: {
                callbacks: {
                    label: function(context) {
                        const count = context.raw || 0;
                        const pct = totalNations > 0 ? ((count / totalNations) * 100).toFixed(1) : 0;
                        return ` จำนวน: ${count.toLocaleString()} คน (${pct}%)`;
                    }
                }
            }
        } 
    });

    // 4. Risk Group & Type
    const riskGroups = [...new Set(rawData.map(d => d.risk_group))];
    const riskTypes = [...new Set(rawData.map(d => d.risk_type))];
    
    const datasets = riskTypes.map((type, i) => {
        const colors = ['#3b82f6', '#f59e0b', '#ef4444', '#10b981', '#8b5cf6', '#64748b'];
        return {
            label: type,
            data: riskGroups.map(group => 
                filteredData.filter(d => d.risk_group === group && d.risk_type === type).length
            ),
            backgroundColor: colors[i % colors.length]
        };
    });

    createOrUpdateChart('riskChart', 'bar', {
        labels: riskGroups,
        datasets: datasets
    }, { 
        responsive: true, 
        maintainAspectRatio: false,
        scales: {
            x: { stacked: true },
            y: { stacked: true }
        }
    });

    // 5. RX_RESULT Chart (ผลการรักษา แยก OPD / IPD หรือตามแผนกย่อย)
    updateRxResultChart();

    // 6. B24_RESULT Chart (ผลตรวจ B24/HIV)
    renderCategoryChart('b24ResultChart', 'b24_result', 'doughnut', [
        '#10b981', '#ef4444', '#64748b', '#f59e0b', '#3b82f6'
    ]);

    // 7. SUMMARY Chart (ผลสรุปทางห้องปฏิบัติการ B-/B+)
    renderCategoryChart('summaryChart', 'summary', 'doughnut', [
        '#3b82f6', '#f59e0b', '#10b981', '#ef4444', '#8b5cf6'
    ]);

    // 8. REGIS_TYPE Chart (ประเภทการขึ้นทะเบียน - Top 5)
    renderCategoryChart('regisTypeChart', 'regis_type', 'bar', [
        '#8b5cf6', '#3b82f6', '#10b981', '#f59e0b', '#ec4899', '#64748b'
    ]);

    // 9. CLASSIFY Chart (การจำแนกประเภทวัณโรค)
    renderCategoryChart('classifyChart', 'classify', 'doughnut', [
        '#06b6d4', '#a855f7', '#f97316', '#10b981', '#64748b'
    ]);

    // 10. AFB_RESULT Chart (ผลตรวจเสมหะ AFB_RESULT)
    renderCategoryChart('occNameChart', 'afb_result', 'bar', [
        '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4', '#64748b'
    ]);
}

const BMI_CATEGORIES = [
    { key: 'ผอม (<18.5)', color: '#3b82f6' },
    { key: 'ปกติ (18.5–22.9)', color: '#10b981' },
    { key: 'ท้วม (23.0–24.9)', color: '#f59e0b' },
    { key: 'อ้วนระดับ 1 (25.0–29.9)', color: '#f97316' },
    { key: 'อ้วนระดับ 2 (≥30.0)', color: '#ef4444' }
];

function computeBmiCounts() {
    const counts = {};
    BMI_CATEGORIES.forEach(c => { counts[c.key] = 0; });
    let recorded = 0;
    let missing = 0;
    let sumBmi = 0;

    filteredData.forEach(d => {
        const val = (d.bmi !== undefined && d.bmi !== null && !isNaN(d.bmi)) ? d.bmi : extractBmiFromAddr(d.rawAddr || d.addr);
        if (val === null) {
            missing++;
            return;
        }
        const grp = interpretBmiThai(val);
        counts[grp] = (counts[grp] || 0) + 1;
        recorded++;
        sumBmi += val;
    });

    const avgBmi = recorded > 0 ? (sumBmi / recorded).toFixed(1) : '-';
    return { counts, recorded, missing, total: filteredData.length, avgBmi };
}

function updateBmiChart() {
    const canvas = document.getElementById('bmiChart');
    if (!canvas) return;
    const summaryEl = document.getElementById('bmiSummaryNote');
    const { counts, recorded, missing, total, avgBmi } = computeBmiCounts();

    if (summaryEl) {
        summaryEl.innerHTML = recorded > 0
            ? `บันทึก BMI แล้ว <strong>${recorded.toLocaleString()}</strong> / ${total.toLocaleString()} ราย • ค่าเฉลี่ย <strong>${avgBmi}</strong> • <span style="color:#fbbf24;">ไม่ระบุ BMI: ${missing.toLocaleString()} ราย</span>`
            : `ยังไม่มีข้อมูล BMI (ไม่ระบุ ${missing.toLocaleString()} / ${total.toLocaleString()} ราย)`;
    }

    if (charts['bmiChart']) {
        charts['bmiChart'].destroy();
        delete charts['bmiChart'];
    }

    const labels = BMI_CATEGORIES.map(c => c.key);
    const dataVals = BMI_CATEGORIES.map(c => counts[c.key] || 0);
    const colors = BMI_CATEGORIES.map(c => c.color);
    const isLight = document.body.classList.contains('theme-migrant');

    const ctx = canvas.getContext('2d');
    charts['bmiChart'] = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: labels,
            datasets: [{
                label: 'จำนวนผู้ป่วย (คน)',
                data: dataVals,
                backgroundColor: colors,
                borderRadius: 6,
                maxBarThickness: 56
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { display: false },
                tooltip: {
                    callbacks: {
                        label: (context) => {
                            const v = context.raw || 0;
                            const pctRecorded = recorded > 0 ? ((v / recorded) * 100).toFixed(1) : '0.0';
                            return ` ${v.toLocaleString()} คน (${pctRecorded}% ของผู้มีผล BMI)`;
                        }
                    }
                }
            },
            scales: {
                x: {
                    ticks: {
                        color: isLight ? '#3b1824' : '#c8e4d8',
                        font: { size: 11.5, weight: '500' }
                    },
                    grid: { display: false }
                },
                y: {
                    beginAtZero: true,
                    ticks: {
                        stepSize: 1,
                        precision: 0,
                        color: isLight ? '#5c2d3e' : '#9ec5b5',
                        callback: v => Number.isInteger(v) ? v + ' คน' : ''
                    },
                    grid: {
                        color: isLight ? 'rgba(139,71,95,0.12)' : 'rgba(158,197,181,0.12)'
                    }
                }
            }
        }
    });
}

function updateBmiTable() {
    const tbody = document.getElementById('bmiTableBody');
    const tfoot = document.getElementById('bmiTableFoot');
    if (!tbody) return;

    const { counts, recorded, missing, total } = computeBmiCounts();
    if (total === 0) {
        tbody.innerHTML = '<tr><td colspan="5" style="text-align:center;padding:20px;">ไม่พบข้อมูล</td></tr>';
        if (tfoot) tfoot.innerHTML = '';
        return;
    }

    let html = BMI_CATEGORIES.map((c, idx) => {
        const cnt = counts[c.key] || 0;
        const pctRec = recorded > 0 ? ((cnt / recorded) * 100).toFixed(1) : '0.0';
        const pctAll = total > 0 ? ((cnt / total) * 100).toFixed(1) : '0.0';
        return `<tr>
            <td style="text-align:center;color:var(--text-muted);font-weight:500;">${idx + 1}</td>
            <td><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:${c.color};margin-right:7px;"></span><strong>${c.key}</strong></td>
            <td style="text-align:right;font-weight:600;">${cnt.toLocaleString()}</td>
            <td style="text-align:right;font-weight:600;color:${c.color};">${pctRec}%</td>
            <td style="text-align:right;color:var(--text-muted);">${pctAll}%</td>
        </tr>`;
    }).join('');

    const missingPct = total > 0 ? ((missing / total) * 100).toFixed(1) : '0.0';
    html += `<tr style="opacity:0.8;">
        <td style="text-align:center;color:var(--text-muted);">-</td>
        <td><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:#64748b;margin-right:7px;"></span><strong>ไม่ระบุ BMI</strong></td>
        <td style="text-align:right;font-weight:600;">${missing.toLocaleString()}</td>
        <td style="text-align:right;color:var(--text-muted);">-</td>
        <td style="text-align:right;color:#fbbf24;font-weight:600;">${missingPct}%</td>
    </tr>`;

    tbody.innerHTML = html;
    if (tfoot) {
        tfoot.innerHTML = `<tr>
            <td style="text-align:center;"><strong>รวม</strong></td>
            <td><strong>บันทึก BMI แล้ว ${recorded.toLocaleString()} ราย (ไม่ระบุ ${missing.toLocaleString()} ราย)</strong></td>
            <td style="text-align:right;font-weight:700;">${total.toLocaleString()} คน</td>
            <td style="text-align:right;font-weight:700;color:#10b981;">100.0%</td>
            <td style="text-align:right;font-weight:700;color:#3b82f6;">100.0%</td>
        </tr>`;
    }
}

// ==========================================
// RX_RESULT BREAKDOWN (OPD / IPD & Sub-Department)
// ==========================================
let rxViewMode = 'group'; // 'group' (แยก OPD/IPD/ไม่ระบุ) | 'total' (รวมทั้งหมด)
let rxControlsBound = false;

// สร้างแถบเครื่องมือแยก OPD/IPD อัตโนมัติ หากไฟล์ index.html ยังเป็นเวอร์ชันเดิมหรือติดแคช
function ensureRxToolbar() {
    if (document.getElementById('rxDeptSelect')) return;
    const chartCont = document.getElementById('rxResultChartContainer');
    if (!chartCont || !chartCont.parentElement) return;

    if (!document.getElementById('rxAutoStyle')) {
        const st = document.createElement('style');
        st.id = 'rxAutoStyle';
        st.textContent = `
            .rx-filter-toolbar{display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin-bottom:10px;padding:6px 8px;background:rgba(15,23,42,0.55);border:1px solid rgba(51,65,85,0.6);border-radius:8px;}
            .rx-filter-label{font-size:11.5px;color:#94a3b8;font-weight:500;}
            .rx-mode-chips{display:inline-flex;gap:4px;}
            .rx-chip{background:rgba(30,41,59,0.85);border:1px solid #334155;color:#94a3b8;padding:3px 9px;border-radius:6px;font-size:11px;font-weight:500;cursor:pointer;transition:all .18s ease;}
            .rx-chip:hover{color:#f8fafc;border-color:#475569;}
            .rx-chip.active{background:#10b981;border-color:#10b981;color:#052e16;font-weight:700;}
            .rx-dept-select{margin-left:auto;max-width:175px;background:#0f172a;color:#e2e8f0;border:1px solid #334155;border-radius:6px;padding:3px 8px;font-size:11.5px;cursor:pointer;}
        `;
        document.head.appendChild(st);
    }

    const bar = document.createElement('div');
    bar.className = 'rx-filter-toolbar';
    bar.innerHTML = `
        <span class="rx-filter-label">มุมมอง:</span>
        <div class="rx-mode-chips">
            <button type="button" class="rx-chip active" data-rx-mode="group">แยก OPD / IPD</button>
            <button type="button" class="rx-chip" data-rx-mode="total">รวมทั้งหมด</button>
        </div>
        <select id="rxDeptSelect" class="rx-dept-select" title="เลือกดูเฉพาะแผนกย่อย OPD / IPD">
            <option value="all">ทุกแผนก (ทั้งหมด)</option>
        </select>
    `;
    chartCont.parentElement.insertBefore(bar, chartCont);

    // เพิ่ม id ให้ thead ของตารางสรุปถ้ายังไม่มี
    const tblCont = document.getElementById('rxResultTableContainer');
    const thead = tblCont ? tblCont.querySelector('thead') : null;
    if (thead && !thead.id) thead.id = 'rxResultTableHead';
}

function setupRxResultControls() {
    ensureRxToolbar();
    if (rxControlsBound) return;
    rxControlsBound = true;

    const chips = document.querySelectorAll('.rx-chip');
    const deptSelect = document.getElementById('rxDeptSelect');

    chips.forEach(chip => {
        chip.addEventListener('click', () => {
            chips.forEach(c => c.classList.remove('active'));
            chip.classList.add('active');
            rxViewMode = chip.getAttribute('data-rx-mode') || 'group';
            updateRxResultChart();
            updateRxResultTable();
        });
    });

    if (deptSelect) {
        deptSelect.addEventListener('change', () => {
            updateRxResultChart();
            updateRxResultTable();
        });
    }
}

function populateRxDeptSelect(opds) {
    ensureRxToolbar();
    const select = document.getElementById('rxDeptSelect');
    if (!select) return;
    const prev = select.value || 'all';
    select.innerHTML = `
        <option value="all">ทุกแผนก (ทั้งหมด)</option>
        <option value="__GROUP_OPD__">🟢 เฉพาะกลุ่ม OPD ทั้งหมด</option>
        <option value="__GROUP_IPD__">🟠 เฉพาะกลุ่ม IPD ทั้งหมด</option>
        <option value="__GROUP_UNK__">⚪ เฉพาะไม่ระบุ OPD/IPD</option>
    `;

    const cleanOpds = (opds || []).filter(o => o && o !== 'ไม่ระบุ OPD');
    const opdList = cleanOpds.filter(o => getOpdGroup(o) === 'OPD').sort();
    const ipdList = cleanOpds.filter(o => getOpdGroup(o) === 'IPD').sort();

    if (opdList.length > 0) {
        const og = document.createElement('optgroup');
        og.label = 'แผนกผู้ป่วยนอก (OPD)';
        opdList.forEach(d => {
            const opt = document.createElement('option');
            opt.value = d;
            opt.textContent = d;
            og.appendChild(opt);
        });
        select.appendChild(og);
    }

    if (ipdList.length > 0) {
        const ig = document.createElement('optgroup');
        ig.label = 'หอผู้ป่วยใน (IPD)';
        ipdList.forEach(d => {
            const opt = document.createElement('option');
            opt.value = d;
            opt.textContent = d;
            ig.appendChild(opt);
        });
        select.appendChild(ig);
    }

    if ([...select.options].some(o => o.value === prev)) {
        select.value = prev;
    }
}

function getRxFilteredRecords() {
    const select = document.getElementById('rxDeptSelect');
    const deptVal = select ? select.value : 'all';
    if (!deptVal || deptVal === 'all') return { rows: filteredData, deptVal: 'all' };
    if (deptVal === '__GROUP_OPD__') return { rows: filteredData.filter(d => getOpdGroup(d.opd) === 'OPD'), deptVal };
    if (deptVal === '__GROUP_IPD__') return { rows: filteredData.filter(d => getOpdGroup(d.opd) === 'IPD'), deptVal };
    if (deptVal === '__GROUP_UNK__') return { rows: filteredData.filter(d => getOpdGroup(d.opd) === 'UNK'), deptVal };
    return { rows: filteredData.filter(d => d.opd === deptVal), deptVal };
}

function aggregateRxData(records) {
    const map = {};
    records.forEach(d => {
        let rx = String(d.rx_result || '').trim();
        if (!rx || rx === '-' || rx === 'null' || rx === 'undefined') rx = 'ไม่ระบุ';
        if (!map[rx]) map[rx] = { total: 0, OPD: 0, IPD: 0, UNK: 0 };
        const grp = getOpdGroup(d.opd);
        map[rx].total++;
        map[rx][grp]++;
    });
    const sortedKeys = Object.keys(map).sort((a, b) => map[b].total - map[a].total);
    return { map, sortedKeys, grandTotal: records.length };
}

function updateRxResultChart() {
    const canvas = document.getElementById('rxResultChart');
    if (!canvas) return;

    const { rows, deptVal } = getRxFilteredRecords();
    const { map, sortedKeys, grandTotal } = aggregateRxData(rows);

    if (grandTotal === 0) {
        createOrUpdateChart('rxResultChart', 'bar', { labels: ['ไม่มีข้อมูล'], datasets: [{ data: [0] }] }, { responsive: true, maintainAspectRatio: false });
        return;
    }

    // Top 5 + อื่นๆ
    const displayKeys = sortedKeys.slice(0, 5);
    const displayMap = {};
    const otherBucket = { total: 0, OPD: 0, IPD: 0, UNK: 0 };

    sortedKeys.forEach((k, idx) => {
        if (idx < 5) {
            displayMap[k] = map[k];
        } else {
            otherBucket.total += map[k].total;
            otherBucket.OPD += map[k].OPD;
            otherBucket.IPD += map[k].IPD;
            otherBucket.UNK += map[k].UNK;
        }
    });

    if (otherBucket.total > 0) {
        displayKeys.push('อื่นๆ');
        displayMap['อื่นๆ'] = otherBucket;
    }

    const labels = displayKeys.map(k => {
        const pct = grandTotal > 0 ? ((displayMap[k].total / grandTotal) * 100).toFixed(1) : '0.0';
        return `${k} (${pct}%)`;
    });

    const isSpecificSingleDept = deptVal !== 'all' && !deptVal.startsWith('__GROUP_');
    const useGroupedBreakdown = (rxViewMode === 'group') && (deptVal === 'all');

    if (useGroupedBreakdown) {
        const hasUnk = displayKeys.some(k => displayMap[k].UNK > 0);
        const datasets = [
            {
                label: 'OPD (ผู้ป่วยนอก)',
                data: displayKeys.map(k => displayMap[k].OPD),
                backgroundColor: '#10b981',
                borderRadius: 4
            },
            {
                label: 'IPD (ผู้ป่วยใน)',
                data: displayKeys.map(k => displayMap[k].IPD),
                backgroundColor: '#f59e0b',
                borderRadius: 4
            }
        ];
        if (hasUnk) {
            datasets.push({
                label: 'ไม่ระบุแผนก',
                data: displayKeys.map(k => displayMap[k].UNK),
                backgroundColor: '#64748b',
                borderRadius: 4
            });
        }

        createOrUpdateChart('rxResultChart', 'bar', { labels, datasets }, {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    display: true,
                    position: 'top',
                    labels: { boxWidth: 10, boxHeight: 10, padding: 10, font: { size: 11, weight: '500' }, color: '#cbd5e1' }
                },
                tooltip: {
                    callbacks: {
                        title: items => {
                            const k = displayKeys[items[0].dataIndex];
                            const tot = displayMap[k].total;
                            const pct = grandTotal > 0 ? ((tot / grandTotal) * 100).toFixed(1) : '0.0';
                            return `${k} — รวม ${tot.toLocaleString()} คน (${pct}%)`;
                        },
                        label: ctx => {
                            const cnt = ctx.raw || 0;
                            const k = displayKeys[ctx.dataIndex];
                            const subTot = displayMap[k].total || 1;
                            const pctInRx = ((cnt / subTot) * 100).toFixed(1);
                            return ` ${ctx.dataset.label}: ${cnt.toLocaleString()} คน (${pctInRx}% ของกลุ่มนี้)`;
                        }
                    }
                }
            },
            scales: {
                x: {
                    stacked: true,
                    grid: { display: false },
                    ticks: { color: '#e2e8f0', font: { size: 10.5 }, maxRotation: 30, minRotation: 0 }
                },
                y: {
                    stacked: true,
                    grid: { color: 'rgba(51, 65, 85, 0.35)' },
                    ticks: { color: '#94a3b8', callback: v => v.toLocaleString() + ' คน' }
                }
            }
        });
    } else {
        const singlePalette = isSpecificSingleDept
            ? (getOpdGroup(deptVal) === 'IPD' ? ['#f59e0b', '#fbbf24', '#d97706', '#ef4444', '#8b5cf6', '#64748b'] : ['#10b981', '#06b6d4', '#3b82f6', '#f59e0b', '#8b5cf6', '#64748b'])
            : ['#10b981', '#06b6d4', '#f59e0b', '#ef4444', '#8b5cf6', '#64748b'];

        createOrUpdateChart('rxResultChart', 'bar', {
            labels,
            datasets: [{
                label: 'จำนวนผู้ป่วย (คน)',
                data: displayKeys.map(k => displayMap[k].total),
                backgroundColor: displayKeys.map((_, i) => singlePalette[i % singlePalette.length]),
                borderRadius: 6,
                maxBarThickness: 50
            }]
        }, {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { display: false },
                tooltip: {
                    callbacks: {
                        label: ctx => {
                            const cnt = ctx.raw || 0;
                            const pct = grandTotal > 0 ? ((cnt / grandTotal) * 100).toFixed(1) : '0.0';
                            return ` จำนวน: ${cnt.toLocaleString()} คน (สัดส่วน ${pct}%)`;
                        }
                    }
                }
            },
            scales: {
                x: { grid: { display: false }, ticks: { color: '#e2e8f0', font: { size: 10.5 }, maxRotation: 30, minRotation: 0 } },
                y: { grid: { color: 'rgba(51, 65, 85, 0.35)' }, ticks: { color: '#94a3b8', callback: v => v.toLocaleString() + ' คน' } }
            }
        });
    }
}

function updateRxResultTable() {
    const thead = document.getElementById('rxResultTableHead');
    const tbody = document.getElementById('rxResultTableBody');
    const tfoot = document.getElementById('rxResultTableFoot');
    if (!tbody) return;

    const { rows, deptVal } = getRxFilteredRecords();
    const { map, sortedKeys, grandTotal } = aggregateRxData(rows);
    const showBreakdownCols = (rxViewMode === 'group') && (deptVal === 'all');

    if (thead) {
        thead.innerHTML = showBreakdownCols
            ? `<tr>
                <th style="width:40px;text-align:center;">#</th>
                <th>ผลการรักษา</th>
                <th style="text-align:right; color:#10b981;">OPD</th>
                <th style="text-align:right; color:#f59e0b;">IPD</th>
                <th style="text-align:right; color:#94a3b8;">ไม่ระบุ</th>
                <th style="text-align:right;">รวม</th>
                <th style="text-align:right;">(%)</th>
            </tr>`
            : `<tr>
                <th style="width:45px;text-align:center;">ลำดับ</th>
                <th>ผลการรักษา</th>
                <th style="text-align:right;">ผู้ป่วย (คน)</th>
                <th style="text-align:right;">(%)</th>
            </tr>`;
    }

    if (grandTotal === 0) {
        const cols = showBreakdownCols ? 7 : 4;
        tbody.innerHTML = `<tr><td colspan="${cols}" style="text-align:center;padding:20px;">ไม่พบข้อมูล</td></tr>`;
        if (tfoot) tfoot.innerHTML = '';
        return;
    }

    const palette = ['#10b981', '#06b6d4', '#f59e0b', '#ef4444', '#8b5cf6', '#3b82f6', '#ec4899', '#64748b'];
    let sumOpd = 0, sumIpd = 0, sumUnk = 0;
    let html = '';

    sortedKeys.forEach((key, idx) => {
        const item = map[key];
        sumOpd += item.OPD;
        sumIpd += item.IPD;
        sumUnk += item.UNK;
        const pct = ((item.total / grandTotal) * 100).toFixed(2);
        const dotColor = palette[idx % palette.length];

        if (showBreakdownCols) {
            html += `<tr>
                <td style="text-align:center;color:var(--text-muted);font-weight:500;">${idx + 1}</td>
                <td><span style="display:inline-block;width:9px;height:9px;border-radius:50%;background:${dotColor};margin-right:6px;"></span><strong>${key}</strong></td>
                <td style="text-align:right;color:#10b981;font-weight:600;">${item.OPD.toLocaleString()}</td>
                <td style="text-align:right;color:#f59e0b;font-weight:600;">${item.IPD.toLocaleString()}</td>
                <td style="text-align:right;color:#94a3b8;">${item.UNK.toLocaleString()}</td>
                <td style="text-align:right;font-weight:700;">${item.total.toLocaleString()}</td>
                <td style="text-align:right;font-weight:600;color:${dotColor};">${pct}%</td>
            </tr>`;
        } else {
            html += `<tr>
                <td style="text-align:center;color:var(--text-muted);font-weight:500;">${idx + 1}</td>
                <td><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:${dotColor};margin-right:7px;"></span><strong>${key}</strong></td>
                <td style="text-align:right;font-weight:600;">${item.total.toLocaleString()}</td>
                <td style="text-align:right;font-weight:600;color:${dotColor};">${pct}%</td>
            </tr>`;
        }
    });

    tbody.innerHTML = html;

    if (tfoot) {
        tfoot.innerHTML = showBreakdownCols
            ? `<tr>
                <td style="text-align:center;"><strong>รวม</strong></td>
                <td><strong>รวมทั้งหมด</strong></td>
                <td style="text-align:right;font-weight:700;color:#10b981;">${sumOpd.toLocaleString()}</td>
                <td style="text-align:right;font-weight:700;color:#f59e0b;">${sumIpd.toLocaleString()}</td>
                <td style="text-align:right;font-weight:700;color:#94a3b8;">${sumUnk.toLocaleString()}</td>
                <td style="text-align:right;font-weight:700;">${grandTotal.toLocaleString()}</td>
                <td style="text-align:right;font-weight:700;color:#3b82f6;">100.0%</td>
            </tr>`
            : `<tr>
                <td style="text-align:center;"><strong>รวม</strong></td>
                <td><strong>รวมทั้งหมด</strong></td>
                <td style="text-align:right;font-weight:700;">${grandTotal.toLocaleString()} คน</td>
                <td style="text-align:right;font-weight:700;color:#3b82f6;">100.0%</td>
            </tr>`;
    }
}

function renderCategoryChart(canvasId, fieldKey, chartType = 'doughnut', palette = null) {
    const canvas = document.getElementById(canvasId);
    if (!canvas) return;

    const counts = {};
    let total = 0;

    filteredData.forEach(d => {
        let val = (d[fieldKey] || '').trim();
        if (!val || val === '-' || val === 'null' || val === 'undefined') {
            val = 'ไม่ระบุ';
        }
        counts[val] = (counts[val] || 0) + 1;
        total++;
    });

    if (total === 0) return;

    const sortedKeys = Object.keys(counts).sort((a, b) => counts[b] - counts[a]);

    // นโยบายเริ่มต้น 5 รายการแรก (Top 5)
    let displayKeys = sortedKeys.slice(0, 5);
    let displayCounts = {};
    let otherCount = 0;

    sortedKeys.forEach((k, idx) => {
        if (idx < 5) {
            displayCounts[k] = counts[k];
        } else {
            otherCount += counts[k];
        }
    });

    if (otherCount > 0) {
        displayKeys.push('อื่นๆ');
        displayCounts['อื่นๆ'] = otherCount;
    }

    const defaultColors = ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4', '#64748b'];
    const colors = palette || defaultColors;
    const isBar = chartType === 'bar';

    // แสดงทั้งชื่อ จำนวนคน และ สัดส่วน %
    const labels = displayKeys.map(k => {
        const count = displayCounts[k];
        const pct = total > 0 ? ((count / total) * 100).toFixed(1) : '0.0';
        return isBar ? `${k} (${pct}%)` : `${k}: ${count.toLocaleString()} คน (${pct}%)`;
    });

    const data = {
        labels: labels,
        datasets: [{
            data: displayKeys.map(k => displayCounts[k]),
            backgroundColor: displayKeys.map((k, i) => colors[i % colors.length]),
            borderWidth: 0,
            borderRadius: isBar ? 6 : 0,
            hoverOffset: isBar ? 0 : 6
        }]
    };

    const options = {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: {
                display: !isBar,
                position: 'bottom',
                labels: {
                    padding: 12,
                    font: { size: 11.5, weight: '500' },
                    color: '#cbd5e1'
                }
            },
            tooltip: {
                callbacks: {
                    label: function(context) {
                        const count = context.raw || 0;
                        const pct = total > 0 ? ((count / total) * 100).toFixed(1) : '0.0';
                        return ` จำนวน: ${count.toLocaleString()} คน (สัดส่วน ${pct}%)`;
                    }
                }
            }
        }
    };

    if (isBar) {
        options.plugins.legend = { display: false };
        options.scales = {
            x: {
                grid: { display: false },
                ticks: { color: '#e2e8f0', font: { size: 11.5, weight: '500' }, maxRotation: 30, minRotation: 0 }
            },
            y: {
                grid: { color: 'rgba(51, 65, 85, 0.4)' },
                ticks: { color: '#94a3b8', callback: function(value) { return value.toLocaleString() + ' คน'; } }
            }
        };
    } else {
        options.cutout = '62%';
    }

    createOrUpdateChart(canvasId, chartType, data, options);
}

// ==========================================
// EXCEL IMPORT & GOOGLE SHEET SYNC LOGIC
// ==========================================
function setupExcelImport() {
    const inputHeader = document.getElementById('excelFileInputHeader');
    const inputSidebar = document.getElementById('excelFileInputSidebar');
    const modal = document.getElementById('importModal');
    const closeBtn = document.getElementById('closeImportModal');
    const confirmBtn = document.getElementById('confirmImportModal');

    // Settings Modal Elements
    const btnSettingsHeader = document.getElementById('btnOpenSheetSettingsHeader');
    const btnSettingsSidebar = document.getElementById('btnOpenSheetSettingsSidebar');
    const settingsModal = document.getElementById('sheetSettingsModal');
    const closeSettingsBtn = document.getElementById('closeSheetSettingsModal');
    const inputUrl = document.getElementById('inputWebAppUrl');
    const btnSaveUrl = document.getElementById('btnSaveWebAppUrl');
    const btnTestUrl = document.getElementById('btnTestWebAppUrl');
    const statusBox = document.getElementById('connectionStatusBox');

    const btnTriggerImport = document.getElementById('btnTriggerExcelImportSidebar');
    if (btnTriggerImport) {
        btnTriggerImport.addEventListener('click', () => {
            requestMainPasscode('main_import');
        });
    }

    if (inputHeader) {
        inputHeader.addEventListener('change', (e) => {
            if (e.target.files && e.target.files[0]) {
                handleExcelFile(e.target.files[0]);
                e.target.value = '';
            }
        });
    }

    if (inputSidebar) {
        inputSidebar.addEventListener('change', (e) => {
            if (e.target.files && e.target.files[0]) {
                handleExcelFile(e.target.files[0]);
                e.target.value = '';
            }
        });
    }

    const closeModal = () => {
        if (modal) modal.style.display = 'none';
    };

    if (closeBtn) closeBtn.addEventListener('click', closeModal);
    if (confirmBtn) confirmBtn.addEventListener('click', closeModal);
    if (modal) {
        modal.addEventListener('click', (e) => {
            if (e.target === modal) closeModal();
        });
    }

    // Settings Modal Handlers
    const renderSettingsStatus = () => {
        if (inputUrl) inputUrl.value = GOOGLE_SCRIPT_WEBAPP_URL || '';
        if (statusBox) {
            if (GOOGLE_SCRIPT_WEBAPP_URL) {
                statusBox.style.display = 'block';
                statusBox.style.backgroundColor = 'rgba(16, 185, 129, 0.15)';
                statusBox.style.border = '1px solid rgba(16, 185, 129, 0.4)';
                statusBox.style.color = '#34d399';
                statusBox.innerHTML = '🟢 มีการเชื่อมต่อ Web App URL แล้ว (ข้อมูลใหม่จะถูกบันทึกลง Google Sheet อัตโนมัติ)';
            } else {
                statusBox.style.display = 'none';
            }
        }
    };

    const openSettings = () => {
        renderSettingsStatus();
        if (settingsModal) {
            settingsModal.style.zIndex = '10020';
            settingsModal.style.display = 'flex';
        }
        if (!GOOGLE_SCRIPT_WEBAPP_URL && typeof loadSharedWebAppConfig === 'function') {
            loadSharedWebAppConfig().then((foundUrl) => {
                if (foundUrl) renderSettingsStatus();
            });
        }
    };

    const closeSettings = () => {
        if (settingsModal) settingsModal.style.display = 'none';
    };

    if (btnSettingsHeader) btnSettingsHeader.addEventListener('click', openSettings);
    if (btnSettingsSidebar) btnSettingsSidebar.addEventListener('click', openSettings);
    const btnSettingsInForm = document.getElementById('btnOpenSheetSettingsInForm');
    if (btnSettingsInForm) btnSettingsInForm.addEventListener('click', openSettings);
    window.__openSheetSettingsModal = openSettings;
    if (closeSettingsBtn) closeSettingsBtn.addEventListener('click', closeSettings);
    if (settingsModal) {
        settingsModal.addEventListener('click', (e) => {
            if (e.target === settingsModal) closeSettings();
        });
    }

    // Save Web App URL (บันทึกลงเครื่องนี้ + ซิงค์เข้าชีต Config ใน Google Sheet เพื่อให้เครื่องอื่นใช้งานได้เลย)
    if (btnSaveUrl) {
        btnSaveUrl.addEventListener('click', async () => {
            const val = inputUrl ? inputUrl.value.trim() : '';
            GOOGLE_SCRIPT_WEBAPP_URL = val;
            if (val) {
                localStorage.setItem('clinic_google_webapp_url', val);
            } else {
                localStorage.removeItem('clinic_google_webapp_url');
            }

            let syncedToSheet = false;
            let needsAppsScriptUpdate = false;
            let syncWarning = '';

            if (val && /^https:\/\/script\.google\.com\/macros\/s\//i.test(val)) {
                btnSaveUrl.disabled = true;
                if (statusBox) {
                    statusBox.style.display = 'block';
                    statusBox.style.backgroundColor = 'rgba(59, 130, 246, 0.15)';
                    statusBox.style.border = '1px solid rgba(59, 130, 246, 0.4)';
                    statusBox.style.color = '#60a5fa';
                    statusBox.innerHTML = '⏳ กำลังบันทึกและซิงค์ URL ลง Google Sheet (ชีต Config)...';
                }
                try {
                    const res = await fetch(val, {
                        method: 'POST',
                        redirect: 'follow',
                        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                        body: JSON.stringify({ action: 'save_config', webappUrl: val })
                    });
                    const txt = await res.text();
                    const json = JSON.parse(txt);
                    if (json && json.savedConfig === true) {
                        syncedToSheet = true;
                    } else if (json && json.status === 'error') {
                        syncWarning = json.message || 'บันทึกชีต Config ไม่สำเร็จ';
                    } else {
                        needsAppsScriptUpdate = true;
                    }
                } catch (corsOrNetErr) {
                    // กรณีติด CORS จาก file:// ให้ส่งแบบ no-cors แล้วตรวจสอบซ้ำจากชีต Config
                    try {
                        await fetch(val, {
                            method: 'POST',
                            mode: 'no-cors',
                            headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                            body: JSON.stringify({ action: 'save_config', webappUrl: val })
                        });
                        await new Promise(r => setTimeout(r, 1200));
                        const verifiedUrl = await loadSharedWebAppConfig();
                        if (verifiedUrl && verifiedUrl === val) {
                            syncedToSheet = true;
                        } else {
                            needsAppsScriptUpdate = true;
                        }
                    } catch (fallbackErr) {
                        syncWarning = fallbackErr.message || 'ไม่สามารถส่งคำสั่งไปยัง Google Apps Script ได้';
                    }
                } finally {
                    btnSaveUrl.disabled = false;
                }
            } else if (val) {
                syncWarning = 'รูปแบบ URL ไม่ถูกต้อง (ต้องขึ้นต้นด้วย https://script.google.com/macros/s/...)';
            }

            if (statusBox) {
                statusBox.style.display = 'block';
                if (!val) {
                    statusBox.style.backgroundColor = 'rgba(16, 185, 129, 0.15)';
                    statusBox.style.border = '1px solid rgba(16, 185, 129, 0.4)';
                    statusBox.style.color = '#34d399';
                    statusBox.innerHTML = '✅ ล้างค่า URL บนเครื่องนี้เรียบร้อยแล้ว';
                } else if (syncedToSheet) {
                    statusBox.style.backgroundColor = 'rgba(16, 185, 129, 0.15)';
                    statusBox.style.border = '1px solid rgba(16, 185, 129, 0.4)';
                    statusBox.style.color = '#34d399';
                    statusBox.innerHTML = '✅ บันทึกและซิงค์ลง Google Sheet (ชีต Config) เรียบร้อยแล้ว!<br><span style="font-size:12px;">เมื่อเปิดจากคอมพิวเตอร์เครื่องอื่น ระบบจะดึง URL นี้มาใช้งานให้อัตโนมัติ</span>';
                } else if (needsAppsScriptUpdate) {
                    statusBox.style.backgroundColor = 'rgba(245, 158, 11, 0.15)';
                    statusBox.style.border = '1px solid rgba(245, 158, 11, 0.45)';
                    statusBox.style.color = '#fbbf24';
                    statusBox.innerHTML = '🟡 บันทึกบนเครื่องนี้แล้ว แต่ยังไม่ได้ซิงค์ลงชีต <strong>Config</strong>!<br><span style="font-size:12px;">โค้ด Apps Script บน Sheet ยังเป็นเวอร์ชันเก่า กรุณานำไฟล์ <code>google_apps_script.js</code> ล่าสุดไปวางทับแล้วกด Deploy &gt; Manage deployments &gt; แก้ไข &gt; <strong>New version</strong> จากนั้นกดบันทึกอีกครั้ง</span>';
                } else {
                    statusBox.style.backgroundColor = 'rgba(245, 158, 11, 0.15)';
                    statusBox.style.border = '1px solid rgba(245, 158, 11, 0.45)';
                    statusBox.style.color = '#fbbf24';
                    statusBox.innerHTML = '⚠️ บันทึกบนเครื่องนี้แล้ว แต่ซิงค์ข้ามเครื่องไม่สำเร็จ: ' + escapeHtml(syncWarning);
                }
            }
            if (typeof updateMigrantAllSheetStatusBadge === 'function') updateMigrantAllSheetStatusBadge();
            if (!val || syncedToSheet) {
                setTimeout(closeSettings, 1500);
            }
        });
    }

    // Test Web App URL Connection
    if (btnTestUrl) {
        btnTestUrl.addEventListener('click', async () => {
            const val = inputUrl ? inputUrl.value.trim() : '';
            if (!val) {
                alert("กรุณากรอก URL เว็บแอปก่อนทำการทดสอบ");
                return;
            }
            if (statusBox) {
                statusBox.style.display = 'block';
                statusBox.style.backgroundColor = 'rgba(59, 130, 246, 0.15)';
                statusBox.style.border = '1px solid rgba(59, 130, 246, 0.4)';
                statusBox.style.color = '#60a5fa';
                statusBox.innerHTML = '⏳ กำลังทดสอบการเชื่อมต่อกับ Google Apps Script...';
            }

            try {
                // ทดสอบอ่าน JSON ตอบกลับจริงจาก doGet เพื่อตรวจเช็กเวอร์ชัน v2.0
                const pingUrl = val + (val.includes('?') ? '&' : '?') + 'ping=1&_t=' + Date.now();
                let verifiedMsg = '';
                let isOldVer = false;
                try {
                    const res = await fetch(pingUrl, { redirect: 'follow' });
                    const txt = await res.text();
                    const json = JSON.parse(txt);
                    if (json && json.supportsSharedConfig) {
                        verifiedMsg = '🟢 เชื่อมต่อสำเร็จ! (Apps Script v2.1 รองรับซิงค์ข้ามเครื่องครบทุกฟังก์ชัน)';
                    } else if (json && json.supportsMigrantEdit) {
                        isOldVer = true;
                        verifiedMsg = '🟡 เชื่อมต่อได้ แต่ยังไม่รองรับซิงค์ Config ข้ามเครื่อง — กรุณาอัปเดต google_apps_script.js (v2.1) และ Deploy เป็น New version';
                    } else {
                        isOldVer = true;
                        verifiedMsg = '🟡 เชื่อมต่อได้ แต่โค้ด Apps Script ยังเป็นเวอร์ชันเก่า — กรุณา Deploy ไฟล์ google_apps_script.js เป็น New version';
                    }
                } catch (corsErr) {
                    // กรณีติด CORS จาก file:// ให้ทดสอบ ping สำรองแบบ no-cors
                    await fetch(pingUrl, { mode: 'no-cors' });
                    verifiedMsg = '🟢 เชื่อมต่อกับ Google Apps Script สำเร็จ พร้อมใช้งาน!';
                }

                if (statusBox) {
                    statusBox.style.backgroundColor = isOldVer ? 'rgba(245, 158, 11, 0.15)' : 'rgba(16, 185, 129, 0.15)';
                    statusBox.style.border = isOldVer ? '1px solid rgba(245, 158, 11, 0.45)' : '1px solid rgba(16, 185, 129, 0.4)';
                    statusBox.style.color = isOldVer ? '#fbbf24' : '#34d399';
                    statusBox.innerHTML = verifiedMsg;
                }
            } catch (err) {
                if (statusBox) {
                    statusBox.style.backgroundColor = 'rgba(239, 68, 68, 0.15)';
                    statusBox.style.border = '1px solid rgba(239, 68, 68, 0.4)';
                    statusBox.style.color = '#f87171';
                    statusBox.innerHTML = '❌ ไม่สามารถเชื่อมต่อได้: ' + escapeHtml(err.message);
                }
            }
        });
    }
}

async function handleExcelFile(file) {
    if (typeof XLSX === 'undefined') {
        alert("ระบบอ่านไฟล์ Excel (SheetJS) กำลังโหลด กรุณารอสักครู่แล้วลองใหม่อีกครั้ง");
        return;
    }

    const reader = new FileReader();
    reader.onload = async function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            // raw: true = ไม่ให้ SheetJS เดาค่าจากข้อความ (ไฟล์ HTML/CSV) ป้องกันวันที่ 01/10/2568 ถูกอ่านเป็นเดือน/วัน
            const workbook = XLSX.read(data, { type: 'array', cellDates: true, raw: true });
            
            if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
                alert("ไฟล์ Excel ไม่มีแผ่นงาน (Sheet)");
                return;
            }

            // หาแผ่นงานและแถวหัวตารางที่มีคอลัมน์ HN / CID (รองรับไฟล์ที่มีแถวชื่อรายงานอยู่ด้านบน)
            const KEY_HEADERS = ['dt07_hn', 'hn', 'pid', 'cid', 'dt07_cid', 'cidreal', 'dt07_nhso_id', 'id'];
            let worksheet = null;
            let headerRowIdx = 0;
            for (const sn of workbook.SheetNames) {
                const ws = workbook.Sheets[sn];
                const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
                const idx = aoa.slice(0, 30).findIndex(r =>
                    Array.isArray(r) && r.some(c => KEY_HEADERS.includes(cleanHeaderName(c).toLowerCase())));
                if (idx >= 0) { worksheet = ws; headerRowIdx = idx; break; }
            }
            if (!worksheet) {
                const firstWs = workbook.Sheets[workbook.SheetNames[0]];
                const firstRow = (XLSX.utils.sheet_to_json(firstWs, { header: 1, defval: '', raw: true })[0] || [])
                    .slice(0, 12).map(cleanHeaderName).join(', ');
                console.warn('[TB import v36] header not found. First row:', firstRow);
                alert("ไม่พบคอลัมน์ HN หรือ CID ในไฟล์ Excel\nกรุณาตรวจสอบว่าหัวตารางมีคอลัมน์ เช่น DT07_HN, HN, CID, DT07_CID\n\n[v36] หัวตารางที่อ่านได้: " + firstRow.substring(0, 300));
                return;
            }

            // ใช้ raw: true เพื่อไม่ให้เลข CID 13 หลักถูกแปลงเป็น 1.23457E+12 และได้วันที่เป็น Date object
            const rawRows = XLSX.utils.sheet_to_json(worksheet, { defval: '', raw: true, range: headerRowIdx });
            const rows = rawRows.map(normalizeExcelRow);

            if (!rows || rows.length === 0) {
                alert("ไม่พบข้อมูลในไฟล์ Excel ที่เลือก");
                return;
            }

            const wasEmpty = rawData.length === 0;

            // รวบรวม existing identifiers เพื่อตรวจสอบความซ้ำ
            const existingIds = new Set(rawData.map(d => String(d.id || '').trim().toLowerCase()));
            const existingCids = new Set(rawData.filter(d => d.cid).map(d => String(d.cid || '').trim().toLowerCase()));

            const getField = (row, aliases) => {
                for (let alias of aliases) {
                    for (let key in row) {
                        if (key.trim().toLowerCase() === alias.trim().toLowerCase()) {
                            let val = row[key];
                            if (val !== null && val !== undefined && String(val).trim() !== '') {
                                return String(val).trim();
                            }
                        }
                    }
                }
                return '';
            };

            let addedCount = 0;
            let duplicateCount = 0;
            const newRecords = [];
            const newRawExcelRows = [];
            const newFileIds = new Set();

            rows.forEach((row, idx) => {
                let hn = getField(row, ['DT07_HN', 'HN', 'ID', 'PID', 'DT07_NHSO_ID', 'No']);
                let cid = getField(row, ['CID', 'DT07_CID', 'CIDREAL']);

                if (!hn && !cid) {
                    return; // ข้ามแถวที่ไม่มีทั้ง HN และ CID
                }

                let idKey = (hn || cid).toLowerCase();
                let cidKey = cid ? cid.toLowerCase() : '';

                // ตรวจสอบความซ้ำกับข้อมูลเดิมในระบบ หรือซ้ำภายในไฟล์เดียวกัน
                let isDuplicate = existingIds.has(idKey) || (cidKey && existingCids.has(cidKey)) || newFileIds.has(idKey);

                if (isDuplicate) {
                    duplicateCount++;
                    return; // ข้ามข้อมูลที่ซ้ำกันอัตโนมัติ
                }

                // บันทึก ID ที่นำเข้าเพื่อไม่ให้ซ้ำกับแถวถัดไปในไฟล์
                newFileIds.add(idKey);
                if (cidKey) newFileIds.add(cidKey);

                let name = getField(row, ['PNAME', 'NAME', 'ชื่อ-นามสกุล', 'ชื่อ']);
                let date = getField(row, ['DATE_REGIS', 'DT07_DATE_REGIS', 'START_DATE', 'DT07_START_DATE', 'Date', 'วันที่']);
                date = formatDateValue(date);

                let addr = getField(row, ['ADDR', 'Address', 'ที่อยู่']);
                let mu = getField(row, ['MU', 'หมู่']);
                let tam = getField(row, ['TAMBON_PATIENT', 'PTAMBON_NAME', 'ตำบล']);
                let ampRaw = (getField(row, ['AMPUR_PATIENT', 'PAMPUR_NAME', 'AMPUR_NAME', 'อำเภอ'])).trim();
                let prov = getField(row, ['CHANGWAT_PATIENT', 'PCHANGWAT_NAME', 'DT07_CHANGWAT', 'จังหวัด']);

                let addrParts = [];
                if (addr) addrParts.push(addr);
                if (mu) addrParts.push('ม.' + mu);
                if (tam) addrParts.push('ต.' + tam);
                if (ampRaw) addrParts.push('อ.' + ampRaw);
                if (prov) addrParts.push('จ.' + prov);

                let fullAddr = addrParts.length > 0 ? addrParts.join(' ') : (addr || '-');
                let opd = extractOpdFromAddr(addr) || getField(row, ['HOSP_NAME', 'DT07_HOSP_NAME', 'OPD']) || 'ไม่ระบุ OPD';
                let nation = getField(row, ['NATION', 'DT07_PEOPLE_TYPE', 'PEOPLE_TYPE', 'สัญชาติ']) || 'ไทย';
                let risk_group = getField(row, ['RISK_GROUP', 'Risk Group', 'กลุ่มเสี่ยง']) || '-';
                let risk_type = getField(row, ['RISK_TYPE', 'Risk Type', 'ประเภทความเสี่ยง']) || '-';
                let rx_result = getField(row, ['RX_RESULT', 'ผลการรักษา']) || '-';
                let b24_result = getField(row, ['B24_RESULT', 'B24', 'HIV']) || '-';
                let summary = getField(row, ['SUMMARY', 'ผลสรุป']) || '-';
                let regis_type = getField(row, ['REGIS_TYPE', 'ประเภทการขึ้นทะเบียน']) || '-';
                let classify = getField(row, ['CLASSIFY', 'การจำแนก']) || '-';
                let afb_result = getField(row, ['AFB_RESULT', 'ผลตรวจเสมหะ']) || '-';
                let occ_name_th = getField(row, ['OCC_NAME_TH', 'OCC_NAME', 'OCCUPATION', 'อาชีพ']) || '-';
                let group_age_y = getField(row, ['GROUP_AGE_Y', 'GROUP_AGE', 'AGE_GROUP', 'กลุ่มอายุ', 'AGE_Y']) || '-';

                let ampArea = (ampRaw === 'เมืองเชียงราย' || ampRaw.includes('เมืองเชียงราย')) ? 'ในเขตอำเภอเมืองเชียงราย' : 'นอกเขต';

                newRecords.push({
                    id: hn || cid || `PT-IMP-${1000 + idx}`,
                    cid: cid,
                    name: name,
                    date: date || '-',
                    addr: fullAddr,
                    rawAddr: addr,
                    opd: opd,
                    bmi: extractBmiFromAddr(addr),
                    bmi_group: interpretBmiThai(extractBmiFromAddr(addr)),
                    amp: ampArea,
                    ampRaw: ampRaw,
                    nation: nation,
                    risk_group: risk_group,
                    risk_type: risk_type,
                    rx_result: rx_result,
                    b24_result: b24_result,
                    summary: summary,
                    regis_type: regis_type,
                    classify: classify,
                    afb_result: afb_result,
                    occ_name_th: occ_name_th,
                    group_age_y: group_age_y
                });

                newRawExcelRows.push(row);
                addedCount++;
            });

            // อัปเดตเข้าระบบแดชบอร์ดทันที
            if (newRecords.length > 0) {
                rawData = [...newRecords, ...rawData];
                filteredData = [...rawData];
                if (wasEmpty) {
                    // กรณีโหลด Google Sheet ไม่สำเร็จ/ยังไม่โหลด ให้ตั้งค่าแดชบอร์ดทั้งหมด (รวมปุ่มกรอง)
                    initializeDashboard();
                } else {
                    initFilters();
                    updateDashboard();
                }
            }

            // จัดการเรื่องการ Sync บันทึกย้อนกลับลง Google Sheet
            if (addedCount > 0 && typeof ensureWebAppUrl === 'function') {
                await ensureWebAppUrl();
            }
            if (addedCount > 0 && GOOGLE_SCRIPT_WEBAPP_URL) {
                showImportResultModal(file.name, rows.length, addedCount, duplicateCount, rawData.length, 'syncing');
                try {
                    await syncToGoogleSheet(newRawExcelRows);
                    showImportResultModal(file.name, rows.length, addedCount, duplicateCount, rawData.length, 'success');
                } catch (syncErr) {
                    console.error("Google Sheet Sync Error:", syncErr);
                    showImportResultModal(file.name, rows.length, addedCount, duplicateCount, rawData.length, 'error');
                }
            } else if (addedCount > 0 && !GOOGLE_SCRIPT_WEBAPP_URL) {
                showImportResultModal(file.name, rows.length, addedCount, duplicateCount, rawData.length, 'no_url');
            } else {
                showImportResultModal(file.name, rows.length, addedCount, duplicateCount, rawData.length, 'none');
            }

        } catch (err) {
            console.error("Excel Import Error:", err);
            alert("เกิดข้อผิดพลาดในการอ่านไฟล์ Excel: " + err.message);
        }
    };
    reader.readAsArrayBuffer(file);
}

// ล้างชื่อหัวคอลัมน์ (ไฟล์ .xls ที่ export จากระบบ TB เป็น HTML มีข้อความ "TD { mso-number-format:\@; }" ติดมาด้วย)
function cleanHeaderName(h) {
    let s = String(h === null || h === undefined ? '' : h);
    // ตัดทุกอย่างจนถึงเครื่องหมาย } ตัวสุดท้าย (โค้ด CSS ที่ติดมากับหัวคอลัมน์)
    if (s.indexOf('}') >= 0) s = s.substring(s.lastIndexOf('}') + 1);
    return s.replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
}

// แปลงค่าในแต่ละเซลล์ให้เป็นข้อความที่ถูกต้อง (วันที่ -> YYYY-MM-DD, ตัวเลขยาว -> ไม่เป็น E+12)
function normalizeExcelRow(row) {
    const out = {};
    for (const key in row) {
        let v = row[key];
        if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) {
            // ใช้เวลาท้องถิ่น ป้องกันวันที่เลื่อนไป 1 วันจาก timezone
            v = `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, '0')}-${String(v.getDate()).padStart(2, '0')}`;
        } else if (typeof v === 'number') {
            v = Number.isInteger(v) ? v.toFixed(0) : String(v);
        } else if (v === null || v === undefined) {
            v = '';
        } else {
            v = String(v);
        }
        out[cleanHeaderName(key)] = v.trim();
    }
    return out;
}

// ==========================================
// ลบข้อมูลทั้งหมด (แดชบอร์ด + Google Sheet)
// ==========================================
function setupClearAllData() {
    ['btnClearAllHeader', 'btnClearAllSidebar'].forEach(id => {
        const btn = document.getElementById(id);
        if (btn) btn.addEventListener('click', () => requestMainPasscode('main_clear_all'));
    });
}

async function handleClearAllData() {
    const total = rawData.length;
    if (typeof ensureWebAppUrl === 'function') {
        await ensureWebAppUrl();
    }
    const hasSheet = !!GOOGLE_SCRIPT_WEBAPP_URL;

    let msg = `⚠️ ยืนยันการลบข้อมูลผู้ป่วยทั้งหมด ${total.toLocaleString()} ราย?\n\n`;
    msg += hasSheet
        ? '• ข้อมูลบนแดชบอร์ดจะถูกล้าง\n• แถวข้อมูลทั้งหมดใน Google Sheet จะถูกลบ (เก็บเฉพาะหัวตาราง)\n\nการลบนี้ไม่สามารถย้อนกลับได้!'
        : '• ข้อมูลบนแดชบอร์ดจะถูกล้าง\n• ยังไม่ได้เชื่อมต่อ Google Sheet จึงไม่ลบข้อมูลใน Sheet (กดรีเฟรชข้อมูลจะกลับมา)';
    if (!confirm(msg)) return;

    if (hasSheet) {
        const typed = prompt('พิมพ์คำว่า  ลบทั้งหมด  เพื่อยืนยันการลบข้อมูลใน Google Sheet');
        if (typed === null) return;
        if (typed.trim() !== 'ลบทั้งหมด') {
            alert('ข้อความยืนยันไม่ถูกต้อง ยกเลิกการลบข้อมูล');
            return;
        }
    }

    const buttons = ['btnClearAllHeader', 'btnClearAllSidebar'].map(id => document.getElementById(id)).filter(Boolean);
    buttons.forEach(b => b.disabled = true);

    let sheetStatus = '';
    try {
        if (hasSheet) {
            await fetch(GOOGLE_SCRIPT_WEBAPP_URL, {
                method: 'POST',
                mode: 'no-cors',
                headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                body: JSON.stringify({ action: 'clear_all', confirm: 'DELETE_ALL' })
            });
            sheetStatus = '\n\nส่งคำสั่งลบข้อมูลไปยัง Google Sheet แล้ว\n(กรุณาตรวจสอบใน Google Sheet และต้องอัปเดตโค้ด Apps Script เวอร์ชันใหม่ก่อน)';
        }
    } catch (err) {
        console.error('Clear Google Sheet Error:', err);
        sheetStatus = '\n\n❌ ส่งคำสั่งลบไปยัง Google Sheet ไม่สำเร็จ: ' + err.message;
    } finally {
        buttons.forEach(b => b.disabled = false);
    }

    // ล้างข้อมูลบนแดชบอร์ด
    rawData = [];
    filteredData = [];
    try {
        initFilters();
        updateDashboard();
    } catch (err) {
        console.warn('Update after clear:', err);
    }
    const tbody = document.getElementById('tableBody');
    if (tbody) tbody.innerHTML = '<tr><td colspan="7" style="text-align:center; padding: 40px; color: #9ec5b5;">ไม่มีข้อมูลผู้ป่วย — นำเข้าไฟล์ Excel เพื่อเพิ่มข้อมูล</td></tr>';
    updateSummaryCards();
    const statusSidebar = document.getElementById('importStatusSidebar');
    if (statusSidebar) statusSidebar.textContent = 'ลบข้อมูลทั้งหมดแล้ว';

    alert(`🗑️ ลบข้อมูลบนแดชบอร์ดเรียบร้อย (${total.toLocaleString()} ราย)` + sheetStatus);
}

// ฟังก์ชันส่งข้อมูลเข้า Google Apps Script เพื่อเขียนลง Google Sheet
async function syncToGoogleSheet(rows) {
    if (!GOOGLE_SCRIPT_WEBAPP_URL) return;
    const response = await fetch(GOOGLE_SCRIPT_WEBAPP_URL, {
        method: 'POST',
        mode: 'no-cors', // ทำงานได้กับ Apps Script โดยไม่ติดบล็อก CORS
        headers: {
            'Content-Type': 'text/plain;charset=utf-8'
        },
        body: JSON.stringify({ rows: rows })
    });
    return response;
}

function showImportResultModal(fileName, totalRows, addedCount, duplicateCount, totalInSystem, syncStatus = 'none') {
    const modal = document.getElementById('importModal');
    const content = document.getElementById('importModalContent');
    const statusSidebar = document.getElementById('importStatusSidebar');

    if (statusSidebar) {
        statusSidebar.textContent = `นำเข้าล่าสุด: +${addedCount} รายการ`;
    }

    if (!modal || !content) {
        alert(`นำเข้าข้อมูลจาก ${fileName} สำเร็จ!\n- ข้อมูลใหม่ที่เพิ่ม: ${addedCount} รายการ\n- ข้อมูลที่ซ้ำ: ${duplicateCount} รายการ\n- ยอดรวมผู้ป่วยในระบบ: ${totalInSystem} รายการ`);
        return;
    }

    let syncBannerHtml = '';
    if (syncStatus === 'syncing') {
        syncBannerHtml = `
            <div class="sync-banner syncing">
                ⏳ <strong>กำลังบันทึกข้อมูล ${addedCount.toLocaleString()} รายการลงใน Google Sheet...</strong>
            </div>
        `;
    } else if (syncStatus === 'success') {
        syncBannerHtml = `
            <div class="sync-banner success">
                ✅ <strong>บันทึกข้อมูลเข้า Google Sheet เรียบร้อยแล้ว!</strong><br>
                <span style="font-size: 12px; color: #a7f3d0;">แถวใหม่ถูกเขียนลงใน Google Sheet อัตโนมัติแล้ว</span>
            </div>
        `;
    } else if (syncStatus === 'no_url') {
        syncBannerHtml = `
            <div class="sync-banner warning">
                <strong>⚠️ ยังไม่ได้บันทึกลงใน Google Sheet จริง</strong><br>
                <span style="font-size: 12.5px; color: #fde68a;">ข้อมูลแสดงผลบนแดชบอร์ดชั่วคราวแล้ว แต่หากต้องการให้บันทึกลง Google Sheet ถาวรแบบอัตโนมัติ กรุณาเชื่อมต่อ Web App</span>
                <br>
                <button id="modalBtnConfigureSheet" class="btn-configure-sheet">
                    ⚙️ ตั้งค่าเชื่อมต่อ Google Sheet
                </button>
            </div>
        `;
    } else if (syncStatus === 'error') {
        syncBannerHtml = `
            <div class="sync-banner error">
                ❌ <strong>เกิดข้อผิดพลาดในการบันทึกลง Google Sheet</strong><br>
                <span style="font-size: 12px; color: #fecaca;">กรุณาตรวจสอบ URL เว็บแอป หรือสิทธิ์การเข้าถึง (Who has access: Anyone)</span>
            </div>
        `;
    }

    content.innerHTML = `
        <p style="margin-bottom: 8px;"><strong>ชื่อไฟล์:</strong> <span style="color: var(--text-muted);">${fileName}</span></p>
        <p style="margin-bottom: 16px;"><strong>ข้อมูลที่ตรวจพบทั้งหมด:</strong> ${totalRows.toLocaleString()} แถว</p>
        
        <div class="modal-stat-box">
            <div class="stat-item success">
                <span style="font-size: 13px; color: var(--text-muted);">นำเข้าสำเร็จ (ใหม่)</span>
                <div class="num">+${addedCount.toLocaleString()}</div>
            </div>
            <div class="stat-item warning">
                <span style="font-size: 13px; color: var(--text-muted);">ข้อมูลซ้ำเดิม (ข้าม)</span>
                <div class="num">${duplicateCount.toLocaleString()}</div>
            </div>
        </div>

        <div style="background-color: rgba(16, 185, 129, 0.12); border: 1px solid rgba(16, 185, 129, 0.35); border-radius: 8px; padding: 12px; margin-top: 12px;">
            <span style="font-size: 13px; color: var(--primary);">🏥 <strong>ยอดรวมผู้ป่วยในระบบล่าสุด:</strong> ${totalInSystem.toLocaleString()} ราย</span>
        </div>

        ${syncBannerHtml}
    `;

    // Hook up configuration button inside modal if present
    const btnConfig = document.getElementById('modalBtnConfigureSheet');
    if (btnConfig) {
        btnConfig.addEventListener('click', () => {
            modal.style.display = 'none';
            if (typeof window.__openSheetSettingsModal === 'function') {
                window.__openSheetSettingsModal();
            }
        });
    }

    modal.style.display = 'flex';
}

// ==========================================================
// DATASET TABS & TB_MIGRANT DASHBOARD (Tb_Site, Outcome, Ward, Nation, Sex, Hiv)
// ==========================================================
function setupDatasetTabs() {
    ensureMigrantDomFallback();

    const btnMain = document.getElementById('tabBtnMainData');
    const btnMig = document.getElementById('tabBtnMigrantData');

    if (btnMain) btnMain.addEventListener('click', () => switchDatasetTab('main'));
    if (btnMig) btnMig.addEventListener('click', () => switchDatasetTab('migrant'));
    updateSidebarForActiveTab();

    if (!migrantControlsBound) {
        migrantControlsBound = true;

        const searchEl = document.getElementById('migrantSearchInput');
        if (searchEl) searchEl.addEventListener('input', applyMigrantSearch);

        const reloadBtn = document.getElementById('btnReloadMigrant');
        if (reloadBtn) {
            reloadBtn.addEventListener('click', () => {
                const banner = document.getElementById('migrantStatusBanner');
                if (banner) {
                    banner.style.display = 'flex';
                    banner.innerHTML = '<span>⏳ กำลังดึงข้อมูลล่าสุดจากชีต <strong>TB_Migrant</strong>...</span>';
                }
                loadMigrantSheetData(true);
            });
        }

        const bindMigToggle = (cBtnId, tBtnId, cContId, tContId, redrawFn) => {
            const bC = document.getElementById(cBtnId);
            const bT = document.getElementById(tBtnId);
            const cC = document.getElementById(cContId);
            const cT = document.getElementById(tContId);
            if (!bC || !bT) return;
            bC.addEventListener('click', () => {
                bC.classList.add('active');
                bT.classList.remove('active');
                if (cC) cC.style.display = 'block';
                if (cT) cT.style.display = 'none';
                if (redrawFn) redrawFn();
            });
            bT.addEventListener('click', () => {
                bT.classList.add('active');
                bC.classList.remove('active');
                if (cC) cC.style.display = 'none';
                if (cT) cT.style.display = 'block';
            });
        };

        bindMigToggle('btnMigOutcomeChart', 'btnMigOutcomeTable', 'migOutcomeChartCont', 'migOutcomeTableCont', () => updateMigOutcomeChartAndTable());
        bindMigToggle('btnMigSiteChart', 'btnMigSiteTable', 'migSiteChartCont', 'migSiteTableCont', () => renderMigrantField('tb_site', 'migSiteChart', 'migSiteTbody', 'migSiteTfoot', 'doughnut'));
        bindMigToggle('btnMigWardChart', 'btnMigWardTable', 'migWardChartCont', 'migWardTableCont', () => renderMigrantField('ward', 'migWardChart', 'migWardTbody', 'migWardTfoot', 'doughnut'));
        bindMigToggle('btnMigNationChart', 'btnMigNationTable', 'migNationChartCont', 'migNationTableCont', () => renderMigrantField('nation', 'migNationChart', 'migNationTbody', 'migNationTfoot', 'doughnut'));
        bindMigToggle('btnMigSexChart', 'btnMigSexTable', 'migSexChartCont', 'migSexTableCont', () => renderMigrantField('sex', 'migSexChart', 'migSexTbody', 'migSexTfoot', 'doughnut'));
        bindMigToggle('btnMigHivChart', 'btnMigHivTable', 'migHivChartCont', 'migHivTableCont', () => renderMigrantField('hiv', 'migHivChart', 'migHivTbody', 'migHivTfoot', 'doughnut'));

        setupMigrantDateFilterControls();
        setupMigrantEntryFeature();
    }
}

// ป้องกันกรณีเบราว์เซอร์จำไฟล์ index.html เก่าไว้ใน Cache
function ensureMigrantDomFallback() {
    // ซ่อนตารางรายชื่อผู้ป่วยต่างด้าวทันที หากไฟล์ index.html เดิมติดแคชอยู่
    const legacyTbody = document.getElementById('migrantPatientTbody');
    if (legacyTbody && legacyTbody.closest) {
        const card = legacyTbody.closest('.card');
        if (card) card.remove();
    }

    // อัปเดตชื่อหัวข้อการ์ดและปุ่มจาก Tb -> TB แม้กรณีไฟล์ index.html เดิมติดแคช
    const sumCont = document.getElementById('summaryChartContainer');
    if (sumCont && sumCont.parentElement) {
        const h3 = sumCont.parentElement.querySelector('h3');
        if (h3) h3.textContent = '🔬 ผลสรุปแล็ป (TB_site)';
    }
    const occCont = document.getElementById('occNameChartContainer');
    if (occCont && occCont.parentElement) {
        const h3 = occCont.parentElement.querySelector('h3');
        if (h3) h3.textContent = '🔬 ผลตรวจเสมหะ (AFB_RESULT)';
    }
    const tabMigSpan = document.querySelector('#tabBtnMigrantData span:nth-child(2)');
    if (tabMigSpan) tabMigSpan.textContent = 'ผู้ป่วยต่างด้าว (TB_Migrant)';
    const migHeaderTitle = document.querySelector('#migrantDashboardView .dashboard-group-title span:last-child');
    if (migHeaderTitle) migHeaderTitle.textContent = 'รายงานข้อมูลผู้ป่วยวัณโรคต่างด้าว (TB_Migrant)';
    const migSiteTitle = document.querySelector('#migSiteChartCont')?.parentElement?.querySelector('h3');
    if (migSiteTitle) migSiteTitle.textContent = '🫁 ตำแหน่งวัณโรค (TB_Site)';

    if (document.getElementById('tabBtnMigrantData') && document.getElementById('migrantDashboardView')) return;
    const header = document.querySelector('.dashboard-header');
    const mainContent = document.querySelector('.main-content');
    if (!header || !mainContent) return;

    if (!document.getElementById('migrantAutoThemeStyle')) {
        const st = document.createElement('style');
        st.id = 'migrantAutoThemeStyle';
        st.textContent = `
            :root{--bg-color:#0f2920;--surface-color:#16382c;--border-color:#285948;--text-main:#ecfdf5;--text-muted:#9ec5b5;--primary:#10b981;--primary-hover:#059669;}
            body{background-color:#0f2920 !important;color:#ecfdf5 !important;}
            .dataset-tabs-bar{display:inline-flex;flex-wrap:wrap;gap:10px;background:rgba(11,33,25,0.65);border:1px solid #285948;border-radius:14px;padding:6px;margin-bottom:24px;}
            .dataset-tab-btn{display:inline-flex;align-items:center;gap:10px;background:transparent;border:1px solid transparent;color:#9ec5b5;padding:10px 20px;border-radius:10px;font-size:14.5px;font-weight:600;cursor:pointer;}
            .dataset-tab-btn.active{background:linear-gradient(135deg,#10b981,#059669);color:#052e16;font-weight:700;}
            .tab-count-badge{display:inline-flex;align-items:center;justify-content:center;min-width:28px;height:22px;padding:0 8px;border-radius:999px;font-size:12px;font-weight:700;background:rgba(16,185,129,0.18);color:#6ee7b7;}
            .dataset-tab-btn.active .tab-count-badge{background:rgba(5,46,22,0.78);color:#a7f3d0;}
            .migrant-toolbar{display:flex;align-items:center;gap:10px;flex-wrap:wrap;}
        `;
        document.head.appendChild(st);
    }

    let mainView = document.getElementById('mainDashboardView');
    if (!mainView) {
        mainView = document.createElement('div');
        mainView.id = 'mainDashboardView';
        const toWrap = Array.from(mainContent.children || []).filter(el => el !== header);
        toWrap.forEach(el => mainView.appendChild(el));
        mainContent.appendChild(mainView);
    }

    const tabsBar = document.createElement('div');
    tabsBar.className = 'dataset-tabs-bar';
    tabsBar.innerHTML = `
        <button type="button" id="tabBtnMainData" class="dataset-tab-btn active" data-tab="main">
            <span class="tab-icon">🏥</span><span>ข้อมูลผู้ป่วยหลัก (Data)</span><span id="badgeCountMain" class="tab-count-badge">0</span>
        </button>
        <button type="button" id="tabBtnMigrantData" class="dataset-tab-btn" data-tab="migrant">
            <span class="tab-icon">🌏</span><span>ผู้ป่วยต่างด้าว (TB_Migrant)</span><span id="badgeCountMigrant" class="tab-count-badge">0</span>
        </button>
    `;
    header.insertAdjacentElement('afterend', tabsBar);

    const migCardHtml = (title, prefix, chartIcon, height = 250) => `
        <div class="card chart-card">
            <div class="card-header-toggle">
                <h3>${title}</h3>
                <div class="chart-view-toggle">
                    <button type="button" id="btn${prefix}Chart" class="view-toggle-btn active">${chartIcon} กราฟ</button>
                    <button type="button" id="btn${prefix}Table" class="view-toggle-btn">📋 ตาราง</button>
                </div>
            </div>
            <div id="mig${prefix.replace(/^Mig/, '')}ChartCont" class="chart-container" style="height:${height}px;"><canvas id="mig${prefix.replace(/^Mig/, '')}Chart"></canvas></div>
            <div id="mig${prefix.replace(/^Mig/, '')}TableCont" class="opd-summary-table-container scrollable-table-container" style="display:none;height:${height}px;">
                <table class="opd-summary-table"><thead><tr><th style="width:45px;text-align:center;">#</th><th>หมวดหมู่</th><th style="text-align:right;">คน</th><th style="text-align:right;">(%)</th></tr></thead>
                <tbody id="mig${prefix.replace(/^Mig/, '')}Tbody"></tbody><tfoot id="mig${prefix.replace(/^Mig/, '')}Tfoot"></tfoot></table>
            </div>
        </div>`;

    const migView = document.createElement('div');
    migView.id = 'migrantDashboardView';
    migView.style.display = 'none';
    migView.innerHTML = `
        <section class="dashboard-group">
            <div class="dashboard-group-header">
                <div>
                    <div class="dashboard-group-title"><span class="group-icon">🌏</span><span>รายงานข้อมูลผู้ป่วยวัณโรคต่างด้าว (TB_Migrant)</span></div>
                    <div class="dashboard-group-subtitle" style="margin-top:4px;">สรุปผลการรักษา ตำแหน่งวัณโรค แผนกที่รับรักษา สัญชาติ เพศ และผลตรวจ HIV</div>
                </div>
                <div class="migrant-toolbar">
                    <button type="button" id="btnReloadMigrant" class="btn-secondary" style="padding:7px 14px;font-size:12.5px;">🔄 โหลดข้อมูลใหม่</button>
                </div>
            </div>
            <div id="migrantStatusBanner" class="filter-result-badge" style="display:none;"></div>
            <div class="charts-grid-3">
                ${migCardHtml('📊 ผลการรักษา (Outcome)', 'MigOutcome', '📊')}
                ${migCardHtml('🫁 ตำแหน่งวัณโรค (TB_Site)', 'MigSite', '🍩')}
                ${migCardHtml('🏥 แผนกที่รับรักษา (Ward)', 'MigWard', '🍩')}
            </div>
            <div class="charts-grid-3">
                ${migCardHtml('🏳️ สัญชาติ (Nation)', 'MigNation', '🍩')}
                ${migCardHtml('🚻 เพศ (Sex)', 'MigSex', '🍩')}
                ${migCardHtml('🩸 ผลตรวจ HIV (Hiv)', 'MigHiv', '🍩')}
            </div>
        </section>`;
    mainContent.appendChild(migView);
}

function switchDatasetTab(tabName) {
    activeDatasetTab = tabName === 'migrant' ? 'migrant' : 'main';

    // ป้องกันกรณีเบราว์เซอร์จำไฟล์ style.css เก่าไว้ใน Cache
    if (!document.getElementById('migrantDarkPinkBeigeFallbackStyle')) {
        const st = document.createElement('style');
        st.id = 'migrantDarkPinkBeigeFallbackStyle';
        st.textContent = `
            body.theme-migrant{--bg-color:#fce8ef;--surface-color:#fff7fa;--border-color:#e9bed0;--text-main:#3b1824;--text-muted:#6d3c4d;--primary:#d9487b;--primary-hover:#be3566;background-color:#fce8ef !important;color:#3b1824 !important;}
            body.theme-migrant .sidebar{background:linear-gradient(180deg,#f8d7e3 0%,#fce5ee 100%) !important;border-right-color:#e4b2c5 !important;}
            body.theme-migrant .card,body.theme-migrant .chart-card{background-color:#fff7fa !important;border-color:#e9bed0 !important;}
            body.theme-migrant .dashboard-header{background:linear-gradient(135deg,#fff8fb,#fadce7) !important;border-color:#e7b8ca !important;}
        `;
        if (document.head) document.head.appendChild(st);
    }

    // สลับธีมพื้นหลัง: แท็บหลัก = สีเขียวสบายตา, แท็บต่างด้าว = สีชมพูเบสเข้ม
    if (document.body && document.body.classList) {
        document.body.classList.toggle('theme-migrant', activeDatasetTab === 'migrant');
    }

    const btnMain = document.getElementById('tabBtnMainData');
    const btnMig = document.getElementById('tabBtnMigrantData');
    const mainView = document.getElementById('mainDashboardView');
    const migView = document.getElementById('migrantDashboardView');

    if (btnMain) btnMain.classList.toggle('active', activeDatasetTab === 'main');
    if (btnMig) btnMig.classList.toggle('active', activeDatasetTab === 'migrant');
    if (mainView) mainView.style.display = activeDatasetTab === 'main' ? 'block' : 'none';
    if (migView) migView.style.display = activeDatasetTab === 'migrant' ? 'block' : 'none';

    // จัดการแถบ Filters ด้านซ้ายให้สอดคล้องกับแท็บที่เปิดอยู่
    updateSidebarForActiveTab();
    updateSummaryCards();

    if (activeDatasetTab === 'migrant') {
        requestAnimationFrame(() => {
            updateMigrantDashboard();
        });
    } else {
        requestAnimationFrame(() => {
            try {
                updateDashboard();
            } catch (e) {
                console.warn('Redraw main dashboard:', e);
            }
        });
    }
}

function updateSidebarForActiveTab() {
    const filtersBox = document.querySelector('.sidebar .filters');
    if (!filtersBox) return;

    let notice = document.getElementById('sidebarMigrantNotice');
    if (!notice) {
        notice = document.createElement('div');
        notice.id = 'sidebarMigrantNotice';
        notice.className = 'sidebar-migrant-notice';
        notice.style.display = 'none';
        notice.innerHTML = `
            <strong style="color:#f4a3b1; display:block; margin-bottom:4px;">🌏 โหมดผู้ป่วยต่างด้าว (TB_Migrant)</strong>
            กำลังแสดงสรุปกราฟและสถิติทั้ง 6 หมวดจากชีต <code>TB_Migrant</code> แยกต่างหาก
        `;
        filtersBox.prepend(notice);
    }

    const isMig = activeDatasetTab === 'migrant';
    notice.style.display = isMig ? 'block' : 'none';

    // แยกเมนูอย่างชัดเจน:
    // - แท็บข้อมูลผู้ป่วยหลัก: แสดงเฉพาะตัวกรองตามวันที่ + นำเข้าข้อมูล/ลบข้อมูลหลัก
    // - แท็บผู้ป่วยต่างด้าว: แสดงเฉพาะเมนูจัดการข้อมูล TB_Migrant และปุ่มบน Header
    const mainActionsCard = document.getElementById('sidebarMainDataActions');
    if (mainActionsCard) mainActionsCard.style.display = isMig ? 'none' : 'flex';

    const migMenuCard = document.getElementById('sidebarMigrantMenuCard') || filtersBox.querySelector('.import-group');
    if (migMenuCard) migMenuCard.style.display = isMig ? 'flex' : 'none';

    const headerActions = document.getElementById('headerMigrantActions') || document.querySelector('.header-buttons-group');
    if (headerActions) headerActions.style.display = isMig ? 'flex' : 'none';

    Array.from(filtersBox.children || []).forEach(el => {
        if (el.id === 'sidebarMigrantNotice' || el.id === 'sidebarMigrantMenuCard' || el.classList.contains('import-group')) return;
        el.style.display = isMig ? 'none' : '';
    });
}

function loadSharedWebAppConfig() {
    const url = `https://docs.google.com/spreadsheets/d/${SHEET_ID}/gviz/tq?sheet=Config&headers=1&tqx=out:json&_t=${Date.now()}`;
    return new Promise((resolve) => {
        let settled = false;
        const done = (val) => {
            if (!settled) {
                settled = true;
                resolve(val || '');
            }
        };
        try {
            fetch(url)
                .then(res => res.text())
                .then(text => {
                    const match = text.match(/google\.visualization\.Query\.setResponse\(([\s\S]*)\);?/);
                    if (match && match[1]) {
                        const found = window.parseSharedConfigJSONP(JSON.parse(match[1]));
                        done(found);
                    } else {
                        done('');
                    }
                })
                .catch(() => {
                    window.__onSharedConfigLoaded = (found) => done(found);
                    const sc = document.createElement('script');
                    sc.src = `https://docs.google.com/spreadsheets/d/${SHEET_ID}/gviz/tq?sheet=Config&headers=1&tqx=responseHandler:parseSharedConfigJSONP&_t=${Date.now()}`;
                    sc.onerror = () => done('');
                    document.body.appendChild(sc);
                    setTimeout(() => done(GOOGLE_SCRIPT_WEBAPP_URL || ''), 4000);
                });
        } catch (e) {
            console.warn('loadSharedWebAppConfig skip:', e);
            done('');
        }
    });
}

window.parseSharedConfigJSONP = function(response) {
    let foundUrl = '';
    try {
        if (!response || response.status === 'error' || !response.table || !response.table.cols) return '';
        const cols = response.table.cols.map(c => c ? String(c.label || c.id || '').trim().toLowerCase() : '');
        const keyIdx = cols.indexOf('key');
        const valIdx = cols.indexOf('value');

        const rows = response.table.rows || [];
        for (const rw of rows) {
            if (!rw || !rw.c) continue;
            let k = '';
            let v = '';
            if (keyIdx !== -1 && valIdx !== -1) {
                k = rw.c[keyIdx] && rw.c[keyIdx].v ? String(rw.c[keyIdx].v).trim() : '';
                v = rw.c[valIdx] && rw.c[valIdx].v ? String(rw.c[valIdx].v).trim() : '';
            } else {
                // Fallback กรณี GViz ไม่คืนชื่อคอลัมน์ Key/Value (คืน id A, B แทน)
                k = rw.c[0] && rw.c[0].v ? String(rw.c[0].v).trim() : '';
                v = rw.c[1] && rw.c[1].v ? String(rw.c[1].v).trim() : '';
            }
            if (k.toUpperCase() === 'WEBAPP_URL' && /^https:\/\/script\.google\.com\/macros\/s\//i.test(v)) {
                foundUrl = v;
                GOOGLE_SCRIPT_WEBAPP_URL = v;
                try {
                    localStorage.setItem('clinic_google_webapp_url', v);
                } catch (err) {}
                const urlInput = document.getElementById('inputWebAppUrl');
                if (urlInput && !urlInput.value.trim()) urlInput.value = v;
                if (typeof updateMigrantAllSheetStatusBadge === 'function') updateMigrantAllSheetStatusBadge();
                break;
            }
        }
    } catch (err) {
        console.warn('parseSharedConfigJSONP error:', err);
    }
    if (typeof window.__onSharedConfigLoaded === 'function') {
        const cb = window.__onSharedConfigLoaded;
        window.__onSharedConfigLoaded = null;
        cb(foundUrl);
    }
    return foundUrl;
};

async function ensureWebAppUrl() {
    if (GOOGLE_SCRIPT_WEBAPP_URL) return GOOGLE_SCRIPT_WEBAPP_URL;
    await loadSharedWebAppConfig();
    return GOOGLE_SCRIPT_WEBAPP_URL;
}

function loadMigrantSheetData(showLoadedBanner = false) {
    const url = `https://docs.google.com/spreadsheets/d/${SHEET_ID}/gviz/tq?gid=${SHEET_MIGRANT_GID}&tqx=out:json&_t=${Date.now()}`;

    try {
        fetch(url)
            .then(res => res.text())
            .then(text => {
                const match = text.match(/google\.visualization\.Query\.setResponse\(([\s\S]*)\);?/);
                if (match && match[1]) {
                    const jsonData = JSON.parse(match[1]);
                    window.parseMigrantSheetJSONP(jsonData, showLoadedBanner);
                } else {
                    throw new Error('Invalid GViz format for Tb_Migrant');
                }
            })
            .catch(err => {
                console.warn('Migrant fetch failed, trying JSONP script tag:', err);
                loadMigrantViaScriptTag();
            });
    } catch (e) {
        loadMigrantViaScriptTag();
    }
}

function loadMigrantViaScriptTag() {
    const script = document.createElement('script');
    script.src = `${SHEET_MIGRANT_JSONP_URL}&_t=${Date.now()}`;
    script.onerror = function() {
        const banner = document.getElementById('migrantStatusBanner');
        if (banner) {
            banner.style.display = 'flex';
            banner.innerHTML = '<span style="color:#fca5a5;">❌ ไม่สามารถโหลดข้อมูลจากชีต TB_Migrant ได้ กรุณาตรวจสอบการเชื่อมต่ออินเทอร์เน็ต</span>';
        }
    };
    document.body.appendChild(script);
}

function formatMigrantOutcome(raw) {
    const v = String(raw || '').trim();
    if (!v || v === '-' || v.toLowerCase() === 'null' || v.toLowerCase() === 'undefined') return 'ไม่ระบุ';
    const map = {
        'ONTX': 'ONTX (กำลังรักษา)',
        'LTF': 'LTF (ขาดยา)',
        'LTFU': 'LTFU (ขาดยา)',
        'COMPLETE': 'Complete (รักษาครบ)',
        'COMPLETED': 'Completed (รักษาครบ)',
        'CURED': 'Cured (รักษาหาย)',
        'CURE': 'Cure (รักษาหาย)',
        'TOUT': 'TOUT (โอนออก)',
        'DIED': 'Died (เสียชีวิต)',
        'DEAD': 'Died (เสียชีวิต)',
        'FAIL': 'Fail (รักษาล้มเหลว)',
        'FAILED': 'Failed (รักษาล้มเหลว)'
    };
    return map[v.toUpperCase()] || v;
}

function formatMigrantSite(raw) {
    const v = String(raw || '').trim();
    if (!v || v === '-' || v.toLowerCase() === 'null' || v.toLowerCase() === 'undefined') return 'ไม่ระบุ';
    return v;
}

function formatMigrantCleanVal(raw) {
    const v = String(raw || '').trim();
    if (!v || v === '-' || v.toLowerCase() === 'null' || v.toLowerCase() === 'undefined') return 'ไม่ระบุ';
    return v;
}

window.parseMigrantSheetJSONP = function(response, showLoadedBanner = false) {
    try {
        if (!response || response.status === 'error' || !response.table || !response.table.cols) {
            console.error('Tb_Migrant Sheet Error:', response);
            return;
        }

        const cols = response.table.cols.map(c => c ? String(c.label || c.id || '').trim() : '');
        const rows = response.table.rows || [];

        const getCellVal = (row, candidates) => {
            if (!row || !row.c) return '';
            const names = Array.isArray(candidates) ? candidates : [candidates];
            let idx = -1;
            for (const nm of names) {
                idx = cols.findIndex(c => c.toLowerCase() === nm.toLowerCase());
                if (idx !== -1) break;
            }
            if (idx === -1) {
                for (const nm of names) {
                    idx = cols.findIndex(c => c.toLowerCase().includes(nm.toLowerCase()));
                    if (idx !== -1) break;
                }
            }
            if (idx === -1 || !row.c[idx]) return '';
            const cell = row.c[idx];
            if (cell.v === null || cell.v === undefined) return '';
            return (cell.f !== undefined && cell.f !== null) ? String(cell.f).trim() : String(cell.v).trim();
        };

        migrantRawData = rows.map((row, i) => {
            const autoNum = getCellVal(row, ['Auto_num', 'No', 'ลำดับ']);
            const dateRxRaw = getCellVal(row, ['Date_record', 'date_record', 'DATE_RECORD', 'Date_rx', 'Date']);
            const dateRx = dateRxRaw ? formatDateValue(dateRxRaw) : '-';
            const tno = getCellVal(row, ['Tno.', 'Tno', 'TB_NO']);
            const hn = getCellVal(row, ['HN', 'DT07_HN']);
            const fullName = getCellVal(row, ['Name_Lastname', 'Name', 'PNAME']);
            const tbSiteRaw = getCellVal(row, ['Tb_Site', 'Site']);
            const outcomeRaw = getCellVal(row, ['Outcome', 'RX_RESULT']);
            const wardRaw = getCellVal(row, ['Ward', 'OPD']);
            const nationRaw = getCellVal(row, ['Nation', 'NATION']);
            const sexRaw = getCellVal(row, ['Sex', 'SEX']);
            const hivRaw = getCellVal(row, ['Hiv', 'HIV', 'B24_RESULT']);

            return {
                _sheetRow: i + 2,
                seq: autoNum || String(i + 1),
                date_rx_raw: dateRx === '-' ? '' : dateRx,
                date_rx: dateRx || '-',
                tno_raw: tno,
                tno: tno || '-',
                hn_raw: hn,
                hn: hn || '-',
                name_raw: fullName,
                name: fullName || '-',
                tb_site_raw: tbSiteRaw,
                tb_site: formatMigrantSite(tbSiteRaw),
                outcome_raw: outcomeRaw,
                outcome: formatMigrantOutcome(outcomeRaw),
                ward_raw: wardRaw,
                ward: formatMigrantCleanVal(wardRaw),
                nation_raw: nationRaw,
                nation: formatMigrantCleanVal(nationRaw),
                sex_raw: sexRaw,
                sex: formatMigrantCleanVal(sexRaw),
                hiv_raw: hivRaw,
                hiv: formatMigrantCleanVal(hivRaw),
                _hasIdentity: Boolean(autoNum || tno || hn || fullName)
            };
        }).filter(r => r._hasIdentity);

        migrantFilteredData = [...migrantRawData];
        updateSummaryCards();

        const banner = document.getElementById('migrantStatusBanner');
        if (banner) {
            if (showLoadedBanner) {
                banner.style.display = 'flex';
                banner.innerHTML = `<span>✅ อัปเดตข้อมูลชีต <strong>TB_Migrant</strong> เรียบร้อยแล้ว (${migrantRawData.length.toLocaleString()} ราย)</span>`;
                setTimeout(() => { banner.style.display = 'none'; }, 3500);
            } else {
                banner.style.display = 'none';
            }
        }

        if (activeDatasetTab === 'migrant') {
            applyMigrantSearch();
        }
        const allModal = document.getElementById('migrantAllRecordsModal');
        if (allModal && allModal.style.display === 'flex') {
            renderAllMigrantRecordsTable();
        }
    } catch (err) {
        console.error('parseMigrantSheetJSONP error:', err);
    }
};

function setupMigrantDateFilterControls() {
    const startEl = document.getElementById('migrantDateStart');
    const endEl = document.getElementById('migrantDateEnd');
    const applyBtn = document.getElementById('btnApplyMigrantDateFilter');
    const resetBtn = document.getElementById('btnResetMigrantDateFilter');
    const chips = document.querySelectorAll('.mig-preset-chip');

    const clearChipActive = () => {
        chips.forEach(c => c.classList.remove('active'));
    };

    if (startEl) startEl.addEventListener('change', () => { clearChipActive(); applyMigrantSearch(); });
    if (endEl) endEl.addEventListener('change', () => { clearChipActive(); applyMigrantSearch(); });
    if (applyBtn) applyBtn.addEventListener('click', applyMigrantSearch);
    if (resetBtn) resetBtn.addEventListener('click', resetMigrantDateFilter);

    chips.forEach(chip => {
        chip.addEventListener('click', () => {
            chips.forEach(c => c.classList.remove('active'));
            chip.classList.add('active');
            applyMigrantDatePreset(chip.getAttribute('data-mig-preset'));
        });
    });
}

function applyMigrantDatePreset(preset) {
    const startEl = document.getElementById('migrantDateStart');
    const endEl = document.getElementById('migrantDateEnd');
    if (preset === 'all') {
        if (startEl) startEl.value = '';
        if (endEl) endEl.value = '';
        applyMigrantSearch();
        return;
    }

    const now = new Date();
    const toYmd = (dt) => `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
    let start = '';
    let end = '';

    if (preset === 'month') {
        const y = now.getFullYear();
        const m = String(now.getMonth() + 1).padStart(2, '0');
        const lastDay = new Date(y, now.getMonth() + 1, 0).getDate();
        start = `${y}-${m}-01`;
        end = `${y}-${m}-${String(lastDay).padStart(2, '0')}`;
    } else if (preset === 'days30') {
        const startDt = new Date(now.getTime() - (29 * 24 * 60 * 60 * 1000));
        start = toYmd(startDt);
        end = toYmd(now);
    }

    if (startEl) startEl.value = start;
    if (endEl) endEl.value = end;
    applyMigrantSearch();
}

function resetMigrantDateFilter() {
    const startEl = document.getElementById('migrantDateStart');
    const endEl = document.getElementById('migrantDateEnd');
    if (startEl) startEl.value = '';
    if (endEl) endEl.value = '';
    document.querySelectorAll('.mig-preset-chip').forEach(c => {
        c.classList.toggle('active', c.getAttribute('data-mig-preset') === 'all');
    });
    applyMigrantSearch();
}

function applyMigrantSearch() {
    const input = document.getElementById('migrantSearchInput');
    const term = input ? input.value.toLowerCase().trim() : '';
    const startEl = document.getElementById('migrantDateStart');
    const endEl = document.getElementById('migrantDateEnd');
    const startDate = startEl ? String(startEl.value || '').trim() : '';
    const endDate = endEl ? String(endEl.value || '').trim() : '';

    migrantFilteredData = migrantRawData.filter(d => {
        if (startDate || endDate) {
            const dt = d.date_rx_raw || (d.date_rx && d.date_rx !== '-' ? d.date_rx : '');
            if (!dt || !/^\d{4}-\d{2}-\d{2}$/.test(dt)) return false;
            if (startDate && dt < startDate) return false;
            if (endDate && dt > endDate) return false;
        }
        if (term) {
            return (
                d.hn.toLowerCase().includes(term) ||
                d.tno.toLowerCase().includes(term) ||
                d.name.toLowerCase().includes(term) ||
                d.outcome.toLowerCase().includes(term) ||
                d.tb_site.toLowerCase().includes(term) ||
                d.ward.toLowerCase().includes(term) ||
                d.nation.toLowerCase().includes(term) ||
                d.sex.toLowerCase().includes(term) ||
                d.hiv.toLowerCase().includes(term)
            );
        }
        return true;
    });

    const banner = document.getElementById('migrantStatusBanner');
    if (banner) {
        if (startDate || endDate) {
            let rangeTxt = '';
            if (startDate && endDate) rangeTxt = `ตั้งแต่ <strong>${escapeHtml(startDate)}</strong> ถึง <strong>${escapeHtml(endDate)}</strong>`;
            else if (startDate) rangeTxt = `ตั้งแต่วันที่ <strong>${escapeHtml(startDate)}</strong> เป็นต้นไป`;
            else if (endDate) rangeTxt = `ถึงวันที่ <strong>${escapeHtml(endDate)}</strong>`;
            banner.style.display = 'flex';
            banner.innerHTML = `
                <div>📅 <strong>กรองข้อมูลตาม Date Record:</strong> ${rangeTxt} — พบ <strong>${migrantFilteredData.length.toLocaleString()}</strong> คน (จากทั้งหมด ${migrantRawData.length.toLocaleString()} คน)</div>
                <button type="button" id="btnClearMigBannerFilter" style="background: rgba(255,255,255,0.14); border: 1px solid rgba(255,255,255,0.28); color: #fff; padding: 4px 10px; border-radius: 6px; cursor: pointer; font-size: 12px; font-weight: 500;">🔄 แสดงทั้งหมด</button>
            `;
            const clrBtn = document.getElementById('btnClearMigBannerFilter');
            if (clrBtn) clrBtn.addEventListener('click', resetMigrantDateFilter);
        } else {
            banner.style.display = 'none';
        }
    }

    updateSummaryCards();
    updateMigrantDashboard();
}

let migOutcomeWardMode = 'ward'; // 'ward' (แยกตาม Ward) | 'total' (รวมทั้งหมด)
let migOutcomeControlsBound = false;

function setupMigOutcomeWardControls() {
    if (migOutcomeControlsBound) return;
    migOutcomeControlsBound = true;

    const chips = document.querySelectorAll('.mig-ward-chip');
    const select = document.getElementById('migOutcomeWardSelect');

    chips.forEach(chip => {
        chip.addEventListener('click', () => {
            chips.forEach(c => c.classList.remove('active'));
            chip.classList.add('active');
            migOutcomeWardMode = chip.getAttribute('data-mig-ward-mode') || 'ward';
            updateMigOutcomeChartAndTable();
        });
    });

    if (select) {
        select.addEventListener('change', () => {
            updateMigOutcomeChartAndTable();
        });
    }
}

function populateMigOutcomeWardSelect() {
    setupMigOutcomeWardControls();
    const select = document.getElementById('migOutcomeWardSelect');
    if (!select) return;
    const prev = select.value || 'all';
    const wards = [...new Set(migrantFilteredData.map(d => d.ward || 'ไม่ระบุ'))].sort((a, b) => {
        if (a === 'ไม่ระบุ') return 1;
        if (b === 'ไม่ระบุ') return -1;
        return a.localeCompare(b);
    });

    select.innerHTML = '<option value="all">ทุก Ward (ทั้งหมด)</option>';
    wards.forEach(w => {
        const opt = document.createElement('option');
        opt.value = w;
        opt.textContent = w === 'ไม่ระบุ' ? '⚪ ไม่ระบุ Ward' : `🏥 ${w}`;
        select.appendChild(opt);
    });

    if ([...select.options].some(o => o.value === prev)) {
        select.value = prev;
    }
}

function updateMigOutcomeChartAndTable() {
    const select = document.getElementById('migOutcomeWardSelect');
    const selectedWard = select ? select.value : 'all';
    const rows = selectedWard === 'all'
        ? migrantFilteredData
        : migrantFilteredData.filter(d => (d.ward || 'ไม่ระบุ') === selectedWard);

    const total = rows.length;
    const outcomeMap = {};
    const wardTotals = {};

    rows.forEach(d => {
        const out = d.outcome || 'ไม่ระบุ';
        const w = d.ward || 'ไม่ระบุ';
        if (!outcomeMap[out]) outcomeMap[out] = { total: 0, byWard: {} };
        outcomeMap[out].total++;
        outcomeMap[out].byWard[w] = (outcomeMap[out].byWard[w] || 0) + 1;
        wardTotals[w] = (wardTotals[w] || 0) + 1;
    });

    const sortedOutcomes = Object.keys(outcomeMap).sort((a, b) => {
        if (a === 'ไม่ระบุ' && b !== 'ไม่ระบุ') return 1;
        if (b === 'ไม่ระบุ' && a !== 'ไม่ระบุ') return -1;
        return outcomeMap[b].total - outcomeMap[a].total;
    });

    const sortedWards = Object.keys(wardTotals).sort((a, b) => {
        if (a === 'ไม่ระบุ') return 1;
        if (b === 'ไม่ระบุ') return -1;
        return wardTotals[b] - wardTotals[a];
    });

    const wardColor = (w, idx) => {
        const up = w.toUpperCase();
        if (w === 'ไม่ระบุ') return '#a98594';
        if (up.startsWith('OPD')) return '#059669';
        if (up.startsWith('IPD')) return '#d97706';
        const extra = ['#2563eb', '#7c3aed', '#d9487b', '#0d9488'];
        return extra[idx % extra.length];
    };

    const outcomeColor = (key, idx) => {
        if (key === 'ไม่ระบุ') return '#a98594';
        if (key.startsWith('ONTX')) return '#0d9488';
        if (key.startsWith('Complete') || key.startsWith('Cured')) return '#059669';
        if (key.startsWith('LTF')) return '#d97706';
        if (key.startsWith('Died') || key.startsWith('Fail')) return '#dc2626';
        if (key.startsWith('TOUT')) return '#7c3aed';
        const extra = ['#d9487b', '#2563eb', '#059669', '#d97706'];
        return extra[idx % extra.length];
    };

    // 1. วาดกราฟแท่ง Outcome (แยกตาม Ward หรือ รวมทั้งหมด)
    const canvas = document.getElementById('migOutcomeChart');
    if (canvas) {
        if (total === 0) {
            createOrUpdateChart('migOutcomeChart', 'bar', {
                labels: ['ไม่พบข้อมูล'],
                datasets: [{ data: [0], backgroundColor: ['#dfbac8'], borderWidth: 0 }]
            }, { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } } });
        } else {
            const labels = sortedOutcomes.map(k => {
                const pct = ((outcomeMap[k].total / total) * 100).toFixed(1);
                return `${k} (${pct}%)`;
            });

            const useWardBreakdown = (migOutcomeWardMode === 'ward') && (selectedWard === 'all');

            if (useWardBreakdown) {
                const datasets = sortedWards.map((w, idx) => ({
                    label: w === 'ไม่ระบุ' ? 'ไม่ระบุ Ward' : `Ward: ${w}`,
                    data: sortedOutcomes.map(out => outcomeMap[out].byWard[w] || 0),
                    backgroundColor: wardColor(w, idx),
                    borderRadius: 4
                }));

                createOrUpdateChart('migOutcomeChart', 'bar', { labels, datasets }, {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: {
                        legend: {
                            display: true,
                            position: 'top',
                            labels: { boxWidth: 10, boxHeight: 10, padding: 10, font: { size: 11, weight: '600' }, color: '#3b1824' }
                        },
                        tooltip: {
                            callbacks: {
                                title: items => {
                                    const k = sortedOutcomes[items[0].dataIndex];
                                    const tot = outcomeMap[k].total;
                                    const pct = ((tot / total) * 100).toFixed(1);
                                    return `${k} — รวม ${tot.toLocaleString()} คน (${pct}%)`;
                                },
                                label: ctx => {
                                    const cnt = ctx.raw || 0;
                                    const k = sortedOutcomes[ctx.dataIndex];
                                    const subTot = outcomeMap[k].total || 1;
                                    const pctInOut = ((cnt / subTot) * 100).toFixed(1);
                                    return ` ${ctx.dataset.label}: ${cnt.toLocaleString()} คน (${pctInOut}% ของกลุ่มนี้)`;
                                }
                            }
                        }
                    },
                    scales: {
                        x: { stacked: true, grid: { display: false }, ticks: { color: '#3b1824', font: { size: 10.5, weight: '600' }, maxRotation: 28, minRotation: 0 } },
                        y: { stacked: true, beginAtZero: true, grid: { color: 'rgba(180, 105, 130, 0.22)' }, ticks: { precision: 0, color: '#6d3c4d', callback: v => v.toLocaleString() + ' คน' } }
                    }
                });
            } else {
                createOrUpdateChart('migOutcomeChart', 'bar', {
                    labels,
                    datasets: [{
                        label: 'จำนวนผู้ป่วย (คน)',
                        data: sortedOutcomes.map(k => outcomeMap[k].total),
                        backgroundColor: sortedOutcomes.map((k, i) => outcomeColor(k, i)),
                        borderRadius: 6,
                        maxBarThickness: 48
                    }]
                }, {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: {
                        legend: { display: false },
                        tooltip: {
                            callbacks: {
                                label: ctx => {
                                    const cnt = ctx.raw || 0;
                                    const pct = ((cnt / total) * 100).toFixed(1);
                                    return ` จำนวน: ${cnt.toLocaleString()} คน (สัดส่วน ${pct}%)`;
                                }
                            }
                        }
                    },
                    scales: {
                        x: { grid: { display: false }, ticks: { color: '#3b1824', font: { size: 10.5, weight: '600' }, maxRotation: 28, minRotation: 0 } },
                        y: { beginAtZero: true, grid: { color: 'rgba(180, 105, 130, 0.22)' }, ticks: { precision: 0, color: '#6d3c4d', callback: v => v.toLocaleString() + ' คน' } }
                    }
                });
            }
        }
    }

    // 2. วาดตารางสรุป Outcome (แสดงคอลัมน์แยกตาม Ward)
    const thead = document.getElementById('migOutcomeThead');
    const tbody = document.getElementById('migOutcomeTbody');
    const tfoot = document.getElementById('migOutcomeTfoot');
    if (!tbody) return;

    const showWardCols = (migOutcomeWardMode === 'ward') && (selectedWard === 'all') && sortedWards.length > 0;

    if (thead) {
        if (showWardCols) {
            thead.innerHTML = `<tr>
                <th style="width:38px;text-align:center;">#</th>
                <th>Outcome</th>
                ${sortedWards.map((w, idx) => `<th style="text-align:right;color:${wardColor(w, idx)};">${escapeHtml(w === 'ไม่ระบุ' ? 'ไม่ระบุ' : w)}</th>`).join('')}
                <th style="text-align:right;">รวม</th>
                <th style="text-align:right;">(%)</th>
            </tr>`;
        } else {
            thead.innerHTML = `<tr>
                <th style="width:45px;text-align:center;">#</th>
                <th>Outcome</th>
                <th style="text-align:right;">คน</th>
                <th style="text-align:right;">(%)</th>
            </tr>`;
        }
    }

    if (total === 0) {
        const colSpan = showWardCols ? (4 + sortedWards.length) : 4;
        tbody.innerHTML = `<tr><td colspan="${colSpan}" style="text-align:center; padding: 20px; color: var(--text-muted);">ไม่พบข้อมูล</td></tr>`;
        if (tfoot) tfoot.innerHTML = '';
        return;
    }

    tbody.innerHTML = sortedOutcomes.map((k, idx) => {
        const item = outcomeMap[k];
        const pct = ((item.total / total) * 100).toFixed(1);
        const dotColor = outcomeColor(k, idx);
        if (showWardCols) {
            return `<tr>
                <td style="text-align:center;color:var(--text-muted);font-weight:500;">${idx + 1}</td>
                <td><span style="display:inline-block;width:9px;height:9px;border-radius:50%;background:${dotColor};margin-right:6px;"></span><strong>${escapeHtml(k)}</strong></td>
                ${sortedWards.map((w, wi) => `<td style="text-align:right;font-weight:600;color:${wardColor(w, wi)};">${(item.byWard[w] || 0).toLocaleString()}</td>`).join('')}
                <td style="text-align:right;font-weight:700;">${item.total.toLocaleString()}</td>
                <td style="text-align:right;font-weight:600;color:${dotColor};">${pct}%</td>
            </tr>`;
        }
        return `<tr>
            <td style="text-align:center; color: var(--text-muted); font-weight:500;">${idx + 1}</td>
            <td><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:${dotColor};margin-right:7px;"></span><strong>${escapeHtml(k)}</strong></td>
            <td style="text-align:right; font-weight:600;">${item.total.toLocaleString()}</td>
            <td style="text-align:right; font-weight:600; color:${dotColor};">${pct}%</td>
        </tr>`;
    }).join('');

    if (tfoot) {
        if (showWardCols) {
            tfoot.innerHTML = `<tr>
                <td style="text-align:center;"><strong>รวม</strong></td>
                <td><strong>รวมทั้งหมด</strong></td>
                ${sortedWards.map((w, wi) => `<td style="text-align:right;font-weight:700;color:${wardColor(w, wi)};">${(wardTotals[w] || 0).toLocaleString()}</td>`).join('')}
                <td style="text-align:right;font-weight:700;">${total.toLocaleString()}</td>
                <td style="text-align:right;font-weight:700;color:#b8295c;">100.0%</td>
            </tr>`;
        } else {
            tfoot.innerHTML = `<tr>
                <td style="text-align:center;"><strong>รวม</strong></td>
                <td><strong>รวมทั้งหมด</strong></td>
                <td style="text-align:right; font-weight:700;">${total.toLocaleString()} คน</td>
                <td style="text-align:right; font-weight:700; color:#b8295c;">100.0%</td>
            </tr>`;
        }
    }
}

function updateMigrantDashboard() {
    populateMigOutcomeWardSelect();
    updateMigOutcomeChartAndTable();
    renderMigrantField('tb_site', 'migSiteChart', 'migSiteTbody', 'migSiteTfoot', 'doughnut');
    renderMigrantField('ward', 'migWardChart', 'migWardTbody', 'migWardTfoot', 'doughnut');
    renderMigrantField('nation', 'migNationChart', 'migNationTbody', 'migNationTfoot', 'doughnut');
    renderMigrantField('sex', 'migSexChart', 'migSexTbody', 'migSexTfoot', 'doughnut');
    renderMigrantField('hiv', 'migHivChart', 'migHivTbody', 'migHivTfoot', 'doughnut');
}

function renderMigrantField(fieldKey, canvasId, tbodyId, tfootId, chartType = 'doughnut') {
    const counts = {};
    const total = migrantFilteredData.length;

    migrantFilteredData.forEach(d => {
        const val = d[fieldKey] || 'ไม่ระบุ';
        counts[val] = (counts[val] || 0) + 1;
    });

    // จัดเรียงจำนวนมากไปน้อย โดยดัน "ไม่ระบุ" ไว้ท้ายสุดเมื่อมีค่าอื่นร่วมด้วย
    const sortedKeys = Object.keys(counts).sort((a, b) => {
        if (a === 'ไม่ระบุ' && b !== 'ไม่ระบุ') return 1;
        if (b === 'ไม่ระบุ' && a !== 'ไม่ระบุ') return -1;
        return counts[b] - counts[a];
    });

    const vibrantPalette = ['#d9487b', '#0d9488', '#d97706', '#2563eb', '#7c3aed', '#059669', '#e11d48', '#b45309'];
    const getColorForKey = (key, idx) => {
        if (key === 'ไม่ระบุ') return '#a98594';
        if (key.startsWith('ONTX')) return '#0d9488';
        if (key.startsWith('Complete') || key.startsWith('Cured')) return '#059669';
        if (key.startsWith('LTF')) return '#d97706';
        if (key.startsWith('Died') || key.startsWith('Fail')) return '#dc2626';
        if (key.startsWith('TOUT')) return '#7c3aed';
        return vibrantPalette[idx % vibrantPalette.length];
    };

    // 1. วาดกราฟ
    const canvas = document.getElementById(canvasId);
    if (canvas) {
        if (total === 0) {
            createOrUpdateChart(canvasId, chartType === 'bar' ? 'bar' : 'doughnut', {
                labels: ['ไม่พบข้อมูล'],
                datasets: [{ data: chartType === 'bar' ? [0] : [1], backgroundColor: ['#dfbac8'], borderWidth: 0 }]
            }, {
                responsive: true,
                maintainAspectRatio: false,
                plugins: { legend: { display: chartType !== 'bar', position: 'bottom', labels: { color: '#3b1824' } } }
            });
        } else {
            const isBar = chartType === 'bar';
            const labels = sortedKeys.map(k => {
                const cnt = counts[k];
                const pct = ((cnt / total) * 100).toFixed(1);
                return isBar ? `${k} (${pct}%)` : `${k}: ${cnt.toLocaleString()} คน (${pct}%)`;
            });
            const colors = sortedKeys.map((k, i) => getColorForKey(k, i));

            const options = {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: {
                        display: !isBar,
                        position: 'bottom',
                        labels: {
                            padding: 12,
                            font: { size: 11.5, weight: '600' },
                            color: '#3b1824'
                        }
                    },
                    tooltip: {
                        callbacks: {
                            label: ctx => {
                                const cnt = ctx.raw || 0;
                                const pct = total > 0 ? ((cnt / total) * 100).toFixed(1) : '0.0';
                                return ` จำนวน: ${cnt.toLocaleString()} คน (สัดส่วน ${pct}%)`;
                            }
                        }
                    }
                }
            };

            if (isBar) {
                options.scales = {
                    x: {
                        grid: { display: false },
                        ticks: { color: '#3b1824', font: { size: 11, weight: '600' }, maxRotation: 28, minRotation: 0 }
                    },
                    y: {
                        beginAtZero: true,
                        grid: { color: 'rgba(180, 105, 130, 0.22)' },
                        ticks: { precision: 0, color: '#6d3c4d', callback: v => v.toLocaleString() + ' คน' }
                    }
                };
            } else {
                options.cutout = '62%';
            }

            createOrUpdateChart(canvasId, chartType, {
                labels,
                datasets: [{
                    label: 'จำนวนผู้ป่วย (คน)',
                    data: sortedKeys.map(k => counts[k]),
                    backgroundColor: colors,
                    borderWidth: 0,
                    borderRadius: isBar ? 6 : 0,
                    maxBarThickness: isBar ? 48 : undefined,
                    hoverOffset: isBar ? 0 : 6
                }]
            }, options);
        }
    }

    // 2. วาดตารางสรุป
    const tbody = document.getElementById(tbodyId);
    const tfoot = document.getElementById(tfootId);
    if (!tbody) return;

    if (total === 0) {
        tbody.innerHTML = '<tr><td colspan="4" style="text-align:center; padding: 20px; color: var(--text-muted);">ไม่พบข้อมูล</td></tr>';
        if (tfoot) tfoot.innerHTML = '';
        return;
    }

    tbody.innerHTML = sortedKeys.map((k, idx) => {
        const cnt = counts[k];
        const pct = ((cnt / total) * 100).toFixed(1);
        const dotColor = getColorForKey(k, idx);
        return `<tr>
            <td style="text-align:center; color: var(--text-muted); font-weight:500;">${idx + 1}</td>
            <td><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:${dotColor};margin-right:7px;"></span><strong>${k}</strong></td>
            <td style="text-align:right; font-weight:600;">${cnt.toLocaleString()}</td>
            <td style="text-align:right; font-weight:600; color:${dotColor === '#a98594' ? '#6d3c4d' : dotColor};">${pct}%</td>
        </tr>`;
    }).join('');

    if (tfoot) {
        tfoot.innerHTML = `<tr>
            <td style="text-align:center;"><strong>รวม</strong></td>
            <td><strong>รวมทั้งหมด</strong></td>
            <td style="text-align:right; font-weight:700;">${total.toLocaleString()} คน</td>
            <td style="text-align:right; font-weight:700; color:#b8295c;">100.0%</td>
        </tr>`;
    }
}

// ==========================================================
// MIGRANT DATA ENTRY MENU + PASSWORD GATE (5116) + FORM SAVE & EDIT
// ==========================================================
const MIGRANT_FORM_PASSCODE = '5116';
const MAIN_DATA_PASSCODE = '6115';
let migrantFormUnlocked = false;
let editingMigrantIndex = null;
let pendingMigrantAction = { type: 'add' };

function ensureMigrantEntryModalsFallback() {
    const headerGroup = document.querySelector('.header-buttons-group');
    const importGroup = document.querySelector('.sidebar .import-group');
    const oldTabMenuBtn = document.getElementById('btnOpenMigrantEntryMenu');
    if (oldTabMenuBtn) oldTabMenuBtn.remove();
    const oldDivider = document.querySelector('.tabs-bar-divider');
    if (oldDivider) oldDivider.remove();

    // 2. ปุ่มบนแถบเครื่องมือในหน้าต่างผู้ป่วยต่างด้าว (แสดงข้อมูลทั้งหมด + บันทึกข้อมูลใหม่)
    const toolbar = document.querySelector('#migrantDashboardView .migrant-toolbar');
    if (toolbar) {
        if (!document.getElementById('btnOpenMigrantEntryToolbar')) {
            const btnT = document.createElement('button');
            btnT.type = 'button';
            btnT.id = 'btnOpenMigrantEntryToolbar';
            btnT.className = 'btn-migrant-add';
            btnT.style.cssText = 'padding:7px 14px;font-size:13px;';
            btnT.textContent = '📝 บันทึกข้อมูลใหม่';
            toolbar.prepend(btnT);
        }
        if (!document.getElementById('btnShowAllMigrantRecords')) {
            const btnAll = document.createElement('button');
            btnAll.type = 'button';
            btnAll.id = 'btnShowAllMigrantRecords';
            btnAll.className = 'btn-secondary';
            btnAll.style.cssText = 'padding:7px 14px;font-size:13px;';
            btnAll.textContent = '📋 แสดงข้อมูลทั้งหมด';
            toolbar.prepend(btnAll);
        }
    }

    // 3. หน้าต่างรหัสผ่านและฟอร์มบันทึกข้อมูล หาก index.html เดิมติดแคช
    if (!document.getElementById('migrantPasswordModal') && document.body) {
        const pwWrap = document.createElement('div');
        pwWrap.id = 'migrantPasswordModal';
        pwWrap.className = 'modal-overlay';
        pwWrap.style.display = 'none';
        pwWrap.innerHTML = `
            <div class="modal-card" style="max-width:400px;">
                <div class="modal-header"><h3>🔒 ยืนยันรหัสผ่านก่อนบันทึกข้อมูล</h3><button type="button" id="closeMigrantPasswordModal" class="modal-close">&times;</button></div>
                <form id="migrantPasswordForm" autocomplete="off">
                    <div class="modal-body">
                        <p style="margin-bottom:14px;font-size:13.5px;color:var(--text-muted);">กรุณากรอกรหัสผ่านเพื่อเปิดแบบฟอร์มบันทึกข้อมูลผู้ป่วยต่างด้าว (<code>TB_Migrant</code>)</p>
                        <label for="inputMigrantPassword" style="display:block;font-size:13px;font-weight:600;margin-bottom:6px;">รหัสผ่าน (Password):</label>
                        <input type="password" id="inputMigrantPassword" class="filter-input" inputmode="numeric" placeholder="••••" autocomplete="new-password" style="width:100%;font-size:18px;letter-spacing:4px;text-align:center;">
                        <div id="migrantPasswordError" class="migrant-pw-error" style="display:none;margin-top:12px;padding:10px;border-radius:8px;background:rgba(239,68,68,0.14);border:1px solid rgba(239,68,68,0.45);color:#ef4444;font-weight:600;text-align:center;">❌ รหัสผ่านไม่ถูกต้อง ไม่สามารถเปิดแบบฟอร์มได้</div>
                    </div>
                    <div class="modal-footer" style="display:flex;gap:10px;justify-content:flex-end;">
                        <button type="button" id="cancelMigrantPasswordBtn" class="btn-secondary" style="padding:10px 16px;">ยกเลิก</button>
                        <button type="submit" id="confirmMigrantPasswordBtn" class="btn-primary" style="margin-top:0;padding:10px 20px;">🔓 ยืนยันเปิดฟอร์ม</button>
                    </div>
                </form>
            </div>`;
        document.body.appendChild(pwWrap);
    }

    if (!document.getElementById('migrantFormModal') && document.body) {
        const fmWrap = document.createElement('div');
        fmWrap.id = 'migrantFormModal';
        fmWrap.className = 'modal-overlay';
        fmWrap.style.display = 'none';
        fmWrap.innerHTML = `
            <div class="modal-card migrant-form-modal-card" style="max-width:660px;">
                <div class="modal-header"><h3>📝 แบบฟอร์มบันทึกข้อมูลผู้ป่วยต่างด้าว (TB_Migrant)</h3><button type="button" id="closeMigrantFormModal" class="modal-close">&times;</button></div>
                <form id="migrantEntryForm" autocomplete="off">
                    <div class="modal-body" style="max-height:72vh;overflow-y:auto;">
                        <div style="display:grid;grid-template-columns:1fr 1fr;gap:12px 16px;">
                            <div><label style="font-size:12.5px;font-weight:600;">ลำดับ (Auto_num)</label><input type="number" id="migInputAutoNum" class="filter-input" style="width:100%;margin-top:4px;"></div>
                            <div><label style="font-size:12.5px;font-weight:600;">วันที่เริ่มรักษา (Date_rx)</label><input type="date" id="migInputDateRx" class="filter-input" style="width:100%;margin-top:4px;"></div>
                            <div><label style="font-size:12.5px;font-weight:600;">เลขทะเบียน (Tno.) *</label><input type="text" id="migInputTno" class="filter-input" placeholder="เช่น ต.28/69" style="width:100%;margin-top:4px;"></div>
                            <div><label style="font-size:12.5px;font-weight:600;">HN *</label><input type="text" id="migInputHn" class="filter-input" placeholder="เช่น 1978837" style="width:100%;margin-top:4px;"></div>
                            <div style="grid-column:1/-1;"><label style="font-size:12.5px;font-weight:600;">ชื่อ - นามสกุล (Name_Lastname) *</label><input type="text" id="migInputName" class="filter-input" style="width:100%;margin-top:4px;"></div>
                            <div><label style="font-size:12.5px;font-weight:600;">ตำแหน่งวัณโรค (TB_Site)</label><input type="text" id="migInputTbSite" list="listMigTbSite" class="filter-input" placeholder="PTB(B+), PTB(B-), EP" style="width:100%;margin-top:4px;"><datalist id="listMigTbSite"><option value="PTB(B+)"><option value="PTB(B-)"><option value="EP"></datalist></div>
                            <div><label style="font-size:12.5px;font-weight:600;">ผลการรักษา (Outcome)</label><input type="text" id="migInputOutcome" class="filter-input" placeholder="เช่น ONTX, Complete, LTF" style="width:100%;margin-top:4px;"></div>
                            <div><label style="font-size:12.5px;font-weight:600;">แผนก (Ward)</label><input type="text" id="migInputWard" class="filter-input" placeholder="เช่น OPD / IPD" style="width:100%;margin-top:4px;"></div>
                            <div><label style="font-size:12.5px;font-weight:600;">สัญชาติ (Nation)</label><input type="text" id="migInputNation" class="filter-input" placeholder="เช่น พม่า, ลาว" style="width:100%;margin-top:4px;"></div>
                            <div><label style="font-size:12.5px;font-weight:600;">เพศ (Sex)</label><input type="text" id="migInputSex" class="filter-input" placeholder="เช่น ชาย / หญิง" style="width:100%;margin-top:4px;"></div>
                            <div><label style="font-size:12.5px;font-weight:600;">ผลตรวจ HIV (Hiv)</label><input type="text" id="migInputHiv" class="filter-input" placeholder="เช่น Negative / Positive" style="width:100%;margin-top:4px;"></div>
                        </div>
                        <div id="migrantFormStatus" style="display:none;margin-top:14px;"></div>
                    </div>
                    <div class="modal-footer" style="display:flex;gap:10px;justify-content:space-between;">
                        <button type="button" id="btnResetMigrantForm" class="btn-secondary" style="padding:9px 14px;">🧹 ล้างค่าฟอร์ม</button>
                        <div style="display:flex;gap:10px;">
                            <button type="button" id="cancelMigrantFormBtn" class="btn-secondary" style="padding:10px 16px;">ปิดหน้าต่าง</button>
                            <button type="submit" id="submitMigrantFormBtn" class="btn-primary" style="margin-top:0;padding:10px 22px;">💾 บันทึกข้อมูล</button>
                        </div>
                    </div>
                </form>
            </div>`;
        document.body.appendChild(fmWrap);
    }
}

function getNextMigrantAutoNum() {
    let maxN = 0;
    migrantRawData.forEach(r => {
        const n = parseInt(r.seq, 10);
        if (!isNaN(n) && n > maxN) maxN = n;
    });
    return Math.max(maxN, migrantRawData.length) + 1;
}

function requestMainPasscode(actionType) {
    requestOpenMigrantForm({ type: actionType });
}

function requestOpenMigrantForm(actionObj = { type: 'add' }) {
    // ล็อกไว้เสมอจนกว่าจะกรอกรหัสผ่านถูกต้อง (5116 สำหรับ TB_Migrant, 6115 สำหรับนำเข้า/ลบข้อมูลหลัก)
    pendingMigrantAction = actionObj || { type: 'add' };
    migrantFormUnlocked = false;
    const fmModal = document.getElementById('migrantFormModal');
    if (fmModal) fmModal.style.display = 'none';

    const pwModal = document.getElementById('migrantPasswordModal');
    const pwInput = document.getElementById('inputMigrantPassword');
    const pwErr = document.getElementById('migrantPasswordError');

    if (pwModal) {
        const titleEl = pwModal.querySelector('.modal-header h3');
        const descEl = pwModal.querySelector('.modal-body p');
        const confirmBtn = document.getElementById('confirmMigrantPasswordBtn');
        if (pendingMigrantAction.type === 'main_import') {
            if (titleEl) titleEl.textContent = '🔒 ยืนยันรหัสผ่านก่อนนำเข้าไฟล์ Excel';
            if (descEl) descEl.innerHTML = 'กรุณากรอกรหัสผ่านเพื่อเปิดหน้าต่างเลือกไฟล์นำเข้าข้อมูล (<code>Data</code>)';
            if (confirmBtn) confirmBtn.textContent = '🔓 ยืนยันนำเข้าข้อมูล';
        } else if (pendingMigrantAction.type === 'main_clear_all') {
            if (titleEl) titleEl.textContent = '🔒 ยืนยันรหัสผ่านก่อนลบข้อมูลทั้งหมด';
            if (descEl) descEl.innerHTML = 'กรุณากรอกรหัสผ่านเพื่อดำเนินการ <strong>ลบข้อมูลทั้งหมด</strong>';
            if (confirmBtn) confirmBtn.textContent = '🔓 ยืนยันลบข้อมูล';
        } else if (pendingMigrantAction.type === 'main_incomplete') {
            if (titleEl) titleEl.textContent = '🔒 ยืนยันรหัสผ่าน (ข้อมูลที่ต้องแก้ไข)';
            if (descEl) descEl.innerHTML = 'กรุณากรอกรหัสผ่านเพื่อดูรายชื่อผู้ป่วยที่บันทึกข้อมูลไม่ครบตามกราฟต่างๆ (<code>Data</code>)';
            if (confirmBtn) confirmBtn.textContent = '🔓 ยืนยันเข้าดูข้อมูล';
        } else {
            if (titleEl) titleEl.textContent = '🔒 ยืนยันรหัสผ่านก่อนบันทึกข้อมูล';
            if (descEl) descEl.innerHTML = 'กรุณากรอกรหัสผ่านเพื่อเปิดแบบฟอร์มบันทึกข้อมูลผู้ป่วยต่างด้าว (<code>TB_Migrant</code>)';
            if (confirmBtn) confirmBtn.textContent = '🔓 ยืนยันเปิดฟอร์ม';
        }
    }

    if (pwInput) pwInput.value = '';
    if (pwErr) pwErr.style.display = 'none';
    if (pwModal) {
        pwModal.style.zIndex = '10040';
        pwModal.style.display = 'flex';
        setTimeout(() => {
            if (pwInput && pwInput.focus) pwInput.focus();
        }, 60);
    }
}

function openUnlockedMigrantForm() {
    if (!migrantFormUnlocked) return; // ป้องกันการเปิดข้ามขั้นตอนรหัสผ่านโดยเด็ดขาด

    const fmModal = document.getElementById('migrantFormModal');
    if (!fmModal) return;
    fmModal.style.zIndex = '10010';

    const titleEl = fmModal.querySelector('.modal-header h3');
    const submitBtn = document.getElementById('submitMigrantFormBtn');
    const statusEl = document.getElementById('migrantFormStatus');
    if (statusEl) statusEl.style.display = 'none';

    if (pendingMigrantAction && pendingMigrantAction.type === 'edit' && typeof pendingMigrantAction.index === 'number') {
        const idx = pendingMigrantAction.index;
        const rec = migrantRawData[idx];
        if (!rec) return;
        editingMigrantIndex = idx;
        if (titleEl) titleEl.textContent = '✏️ แก้ไขข้อมูลผู้ป่วยต่างด้าว (TB_Migrant)';
        if (submitBtn) submitBtn.textContent = '💾 บันทึกการแก้ไข';

        const setVal = (id, v) => {
            const el = document.getElementById(id);
            if (el) el.value = (v && v !== '-' && v !== 'ไม่ระบุ') ? v : '';
        };
        setVal('migInputAutoNum', rec.seq);
        setVal('migInputDateRx', rec.date_rx_raw !== undefined ? rec.date_rx_raw : rec.date_rx);
        setVal('migInputTno', rec.tno_raw !== undefined ? rec.tno_raw : rec.tno);
        setVal('migInputHn', rec.hn_raw !== undefined ? rec.hn_raw : rec.hn);
        setVal('migInputName', rec.name_raw !== undefined ? rec.name_raw : rec.name);
        setVal('migInputTbSite', rec.tb_site_raw !== undefined ? rec.tb_site_raw : rec.tb_site);
        setVal('migInputOutcome', rec.outcome_raw !== undefined ? rec.outcome_raw : rec.outcome);
        setVal('migInputWard', rec.ward_raw !== undefined ? rec.ward_raw : rec.ward);
        setVal('migInputNation', rec.nation_raw !== undefined ? rec.nation_raw : rec.nation);
        setVal('migInputSex', rec.sex_raw !== undefined ? rec.sex_raw : rec.sex);
        setVal('migInputHiv', rec.hiv_raw !== undefined ? rec.hiv_raw : rec.hiv);
    } else {
        editingMigrantIndex = null;
        if (titleEl) titleEl.textContent = '📝 แบบฟอร์มบันทึกข้อมูลผู้ป่วยต่างด้าว (TB_Migrant)';
        if (submitBtn) submitBtn.textContent = '💾 บันทึกข้อมูล';
        resetMigrantEntryFields();
    }

    fmModal.style.display = 'flex';
    updateMigrantFormEmptyHighlights();
    setTimeout(() => {
        const tnoInput = document.getElementById('migInputTno');
        if (tnoInput && tnoInput.focus) tnoInput.focus();
    }, 60);
}

function updateMigrantFormEmptyHighlights() {
    const form = document.getElementById('migrantEntryForm');
    if (!form) return;
    form.querySelectorAll('.filter-input').forEach(el => {
        const val = String(el.value || '').trim();
        el.classList.toggle('field-unfilled', !val);
    });
}

function resetMigrantEntryFields() {
    const autoEl = document.getElementById('migInputAutoNum');
    const dateEl = document.getElementById('migInputDateRx');
    if (autoEl) autoEl.value = String(getNextMigrantAutoNum());
    if (dateEl) {
        const now = new Date();
        const yyyy = now.getFullYear();
        const mm = String(now.getMonth() + 1).padStart(2, '0');
        const dd = String(now.getDate()).padStart(2, '0');
        dateEl.value = `${yyyy}-${mm}-${dd}`;
    }

    ['migInputTno', 'migInputHn', 'migInputName', 'migInputTbSite', 'migInputOutcome', 'migInputWard', 'migInputNation', 'migInputSex', 'migInputHiv'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.value = '';
    });
    updateMigrantFormEmptyHighlights();
}

function closeMigrantFormSafely() {
    editingMigrantIndex = null;
    pendingMigrantAction = { type: 'add' };
    const fmModal = document.getElementById('migrantFormModal');
    if (fmModal) fmModal.style.display = 'none';
    // หากหน้าต่างแสดงข้อมูลทั้งหมดยังเปิดอยู่ ให้คงสิทธิ์ปลดล็อกไว้เพื่อแก้ไขรายการอื่นต่อได้ทันที
    const allModal = document.getElementById('migrantAllRecordsModal');
    if (!allModal || allModal.style.display !== 'flex') {
        migrantFormUnlocked = false;
    }
}

function updateMigrantAllSheetStatusBadge() {
    const pill = document.getElementById('migrantAllSheetStatusPill');
    if (!pill) return;
    if (GOOGLE_SCRIPT_WEBAPP_URL) {
        pill.className = 'sheet-status-pill connected';
        pill.textContent = '🟢 เชื่อมต่อ Google Sheet แล้ว';
        pill.title = GOOGLE_SCRIPT_WEBAPP_URL;
    } else {
        pill.className = 'sheet-status-pill disconnected';
        pill.textContent = '🟠 ยังไม่ได้ตั้งค่า Sheet (บันทึกเฉพาะหน้าจอ)';
        pill.title = 'กรุณากดปุ่ม ⚙️ ตั้งค่า Sheet เพื่อใส่ Web App URL';
    }
}

function openAllMigrantRecordsModal() {
    if (!migrantFormUnlocked) {
        requestOpenMigrantForm({ type: 'all' });
        return;
    }
    const modal = document.getElementById('migrantAllRecordsModal');
    const searchEl = document.getElementById('migrantAllSearchInput');
    if (searchEl) searchEl.value = '';
    updateMigrantAllSheetStatusBadge();
    renderAllMigrantRecordsTable();
    if (modal) {
        modal.style.zIndex = '9990';
        modal.style.display = 'flex';
    }
}

function closeAllMigrantRecordsModal() {
    migrantFormUnlocked = false; // ปิดหน้าต่างแสดงข้อมูลทั้งหมดแล้วต้องใส่รหัสผ่านใหม่เมื่อเปิดอีกครั้ง
    const modal = document.getElementById('migrantAllRecordsModal');
    if (modal) modal.style.display = 'none';
}

function renderAllMigrantRecordsTable() {
    const tbody = document.getElementById('migrantAllTbody');
    const countLabel = document.getElementById('migrantAllCountLabel');
    const searchEl = document.getElementById('migrantAllSearchInput');
    if (!tbody) return;

    const term = searchEl ? searchEl.value.toLowerCase().trim() : '';
    const indexedRows = migrantRawData
        .map((r, idx) => ({ r, idx }))
        .filter(({ r }) => {
            if (!term) return true;
            return (
                r.seq.toLowerCase().includes(term) ||
                r.tno.toLowerCase().includes(term) ||
                r.hn.toLowerCase().includes(term) ||
                r.name.toLowerCase().includes(term) ||
                r.tb_site.toLowerCase().includes(term) ||
                r.outcome.toLowerCase().includes(term) ||
                r.ward.toLowerCase().includes(term) ||
                r.nation.toLowerCase().includes(term) ||
                r.sex.toLowerCase().includes(term) ||
                r.hiv.toLowerCase().includes(term)
            );
        });

    if (countLabel) {
        countLabel.textContent = `ทั้งหมด ${indexedRows.length.toLocaleString()} / ${migrantRawData.length.toLocaleString()} รายการ`;
    }

    if (indexedRows.length === 0) {
        tbody.innerHTML = '<tr><td colspan="12" style="text-align:center; padding: 28px; color: var(--text-muted);">ไม่พบข้อมูลที่ตรงกับคำค้นหา</td></tr>';
        return;
    }

    const isUnfilled = (v) => {
        const s = String(v === null || v === undefined ? '' : v).trim();
        return !s || s === '-' || s === 'ไม่ระบุ';
    };

    const muted = (v) => {
        const safe = escapeHtml(v || '-');
        return isUnfilled(v) ? `<span style="opacity:0.75;">${safe}</span>` : safe;
    };

    const cellCls = (v) => isUnfilled(v) ? ' class="migrant-cell-unfilled"' : '';

    tbody.innerHTML = indexedRows.map(({ r, idx }) => `
        <tr>
            <td style="text-align:center;color:var(--text-muted);">${escapeHtml(r.seq || (idx + 1))}</td>
            <td${cellCls(r.tno)}><strong>${muted(r.tno)}</strong></td>
            <td${cellCls(r.hn)}><strong>${muted(r.hn)}</strong></td>
            <td${cellCls(r.name)}>${muted(r.name)}</td>
            <td${cellCls(r.date_rx)}>${muted(r.date_rx)}</td>
            <td${cellCls(r.tb_site)}>${muted(r.tb_site)}</td>
            <td${cellCls(r.outcome)}>${muted(r.outcome)}</td>
            <td${cellCls(r.ward)}>${muted(r.ward)}</td>
            <td${cellCls(r.nation)}>${muted(r.nation)}</td>
            <td${cellCls(r.sex)}>${muted(r.sex)}</td>
            <td${cellCls(r.hiv)}>${muted(r.hiv)}</td>
            <td style="text-align:center;">
                <button type="button" class="btn-edit-row" data-mig-edit-idx="${idx}">✏️ แก้ไข</button>
            </td>
        </tr>
    `).join('');

    tbody.querySelectorAll('.btn-edit-row').forEach(btn => {
        btn.addEventListener('click', () => {
            const idx = parseInt(btn.getAttribute('data-mig-edit-idx'), 10);
            if (!isNaN(idx)) {
                pendingMigrantAction = { type: 'edit', index: idx };
                if (migrantFormUnlocked) {
                    openUnlockedMigrantForm();
                } else {
                    requestOpenMigrantForm({ type: 'edit', index: idx });
                }
            }
        });
    });
}

function setupMigrantEntryFeature() {
    ensureMigrantEntryModalsFallback();

    ['btnOpenMigrantEntryHeader', 'btnOpenMigrantEntryToolbar', 'btnOpenMigrantEntrySidebar'].forEach(id => {
        const btn = document.getElementById(id);
        if (btn) btn.addEventListener('click', () => requestOpenMigrantForm({ type: 'add' }));
    });

    const btnIncompleteMain = document.getElementById('btnViewIncompleteMain');
    if (btnIncompleteMain) {
        btnIncompleteMain.addEventListener('click', () => requestMainPasscode('main_incomplete'));
    }
    const incModal = document.getElementById('mainIncompleteModal');
    const closeIncBtn = document.getElementById('closeMainIncompleteModal');
    const closeIncFooterBtn = document.getElementById('closeMainIncompleteFooterBtn');
    const incSearchEl = document.getElementById('mainIncompleteSearchInput');
    const incFilterEl = document.getElementById('mainIncompleteFieldFilter');
    if (closeIncBtn) closeIncBtn.addEventListener('click', closeMainIncompleteModal);
    if (closeIncFooterBtn) closeIncFooterBtn.addEventListener('click', closeMainIncompleteModal);
    if (incModal) {
        incModal.addEventListener('click', e => {
            if (e.target === incModal) closeMainIncompleteModal();
        });
    }
    if (incSearchEl) incSearchEl.addEventListener('input', renderMainIncompleteTable);
    if (incFilterEl) incFilterEl.addEventListener('change', renderMainIncompleteTable);

    ['btnShowAllMigrantRecords', 'btnShowAllMigrantSidebar'].forEach(id => {
        const btn = document.getElementById(id);
        if (btn) btn.addEventListener('click', () => requestOpenMigrantForm({ type: 'all' }));
    });

    const allModal = document.getElementById('migrantAllRecordsModal');
    const closeAllBtn = document.getElementById('closeMigrantAllModal');
    const closeAllFooterBtn = document.getElementById('closeMigrantAllFooterBtn');
    const allSearchEl = document.getElementById('migrantAllSearchInput');
    const addFromAllBtn = document.getElementById('btnAddFromAllModal');
    const settingsFromAllBtn = document.getElementById('btnOpenSheetSettingsFromAllModal');

    if (settingsFromAllBtn) {
        settingsFromAllBtn.addEventListener('click', () => {
            if (typeof window.__openSheetSettingsModal === 'function') {
                window.__openSheetSettingsModal();
            }
        });
    }

    if (closeAllBtn) closeAllBtn.addEventListener('click', closeAllMigrantRecordsModal);
    if (closeAllFooterBtn) closeAllFooterBtn.addEventListener('click', closeAllMigrantRecordsModal);
    if (allModal) {
        allModal.addEventListener('click', e => {
            if (e.target === allModal) closeAllMigrantRecordsModal();
        });
    }
    if (allSearchEl) allSearchEl.addEventListener('input', renderAllMigrantRecordsTable);
    if (addFromAllBtn) {
        addFromAllBtn.addEventListener('click', () => {
            pendingMigrantAction = { type: 'add' };
            if (migrantFormUnlocked) {
                openUnlockedMigrantForm();
            } else {
                requestOpenMigrantForm({ type: 'add' });
            }
        });
    }

    const pwModal = document.getElementById('migrantPasswordModal');
    const pwForm = document.getElementById('migrantPasswordForm');
    const pwInput = document.getElementById('inputMigrantPassword');
    const pwErr = document.getElementById('migrantPasswordError');
    const closePwBtn = document.getElementById('closeMigrantPasswordModal');
    const cancelPwBtn = document.getElementById('cancelMigrantPasswordBtn');

    const closePwModal = () => {
        migrantFormUnlocked = false;
        if (pwInput) pwInput.value = '';
        if (pwModal) pwModal.style.display = 'none';
    };

    if (closePwBtn) closePwBtn.addEventListener('click', closePwModal);
    if (cancelPwBtn) cancelPwBtn.addEventListener('click', closePwModal);
    if (pwModal) {
        pwModal.addEventListener('click', e => {
            if (e.target === pwModal) closePwModal();
        });
    }

    if (pwForm) {
        pwForm.addEventListener('submit', e => {
            e.preventDefault();
            const entered = pwInput ? String(pwInput.value || '').trim() : '';

            const isMainAction = pendingMigrantAction && (
                pendingMigrantAction.type === 'main_import' ||
                pendingMigrantAction.type === 'main_clear_all' ||
                pendingMigrantAction.type === 'main_incomplete'
            );
            const expectedPasscode = isMainAction ? MAIN_DATA_PASSCODE : MIGRANT_FORM_PASSCODE;

            if (entered !== expectedPasscode) {
                migrantFormUnlocked = false;
                if (pwErr) {
                    pwErr.style.display = 'block';
                    pwErr.textContent = isMainAction
                        ? '❌ รหัสผ่านไม่ถูกต้อง! ไม่สามารถดำเนินการได้'
                        : '❌ รหัสผ่านไม่ถูกต้อง! ไม่สามารถเปิดแบบฟอร์มบันทึกข้อมูลได้';
                }
                const card = pwModal ? pwModal.querySelector('.modal-card') : null;
                if (card && card.classList) {
                    card.classList.remove('shake-error');
                    void card.offsetWidth;
                    card.classList.add('shake-error');
                }
                if (pwInput) {
                    pwInput.value = '';
                    if (pwInput.focus) pwInput.focus();
                }
                return;
            }

            if (pwInput) pwInput.value = '';
            if (pwErr) pwErr.style.display = 'none';
            if (pwModal) pwModal.style.display = 'none';

            if (pendingMigrantAction && pendingMigrantAction.type === 'main_import') {
                // ไม่เก็บสิทธิ์ปลดล็อกค้างไว้ เพื่อให้ถามรหัส 6115 ทุกครั้งที่กด
                migrantFormUnlocked = false;
                const fileInput = document.getElementById('excelFileInputSidebar') || document.getElementById('excelFileInputHeader');
                if (fileInput) fileInput.click();
            } else if (pendingMigrantAction && pendingMigrantAction.type === 'main_clear_all') {
                migrantFormUnlocked = false;
                handleClearAllData();
            } else if (pendingMigrantAction && pendingMigrantAction.type === 'main_incomplete') {
                migrantFormUnlocked = false;
                openMainIncompleteModal();
            } else if (pendingMigrantAction && pendingMigrantAction.type === 'all') {
                migrantFormUnlocked = true;
                openAllMigrantRecordsModal();
            } else {
                migrantFormUnlocked = true;
                openUnlockedMigrantForm();
            }
        });
    }

    // จัดการเหตุการณ์ในหน้าต่างฟอร์มบันทึกข้อมูล
    const fmModal = document.getElementById('migrantFormModal');
    const fmForm = document.getElementById('migrantEntryForm');
    const closeFmBtn = document.getElementById('closeMigrantFormModal');
    const cancelFmBtn = document.getElementById('cancelMigrantFormBtn');
    const resetFmBtn = document.getElementById('btnResetMigrantForm');

    if (closeFmBtn) closeFmBtn.addEventListener('click', closeMigrantFormSafely);
    if (cancelFmBtn) cancelFmBtn.addEventListener('click', closeMigrantFormSafely);
    if (resetFmBtn) {
        resetFmBtn.addEventListener('click', () => {
            resetMigrantEntryFields();
            const statusEl = document.getElementById('migrantFormStatus');
            if (statusEl) statusEl.style.display = 'none';
        });
    }
    if (fmModal) {
        fmModal.addEventListener('click', e => {
            if (e.target === fmModal) closeMigrantFormSafely();
        });
    }

    if (fmForm) {
        fmForm.addEventListener('submit', handleSaveMigrantRecord);
        fmForm.querySelectorAll('.filter-input').forEach(el => {
            el.addEventListener('input', updateMigrantFormEmptyHighlights);
            el.addEventListener('change', updateMigrantFormEmptyHighlights);
        });
    }

    // กด Escape เพื่อปิดหน้าต่าง Modal บนสุดอย่างปลอดภัย
    document.addEventListener('keydown', e => {
        if (e.key !== 'Escape') return;
        const pw = document.getElementById('migrantPasswordModal');
        const st = document.getElementById('sheetSettingsModal');
        const fm = document.getElementById('migrantFormModal');
        const al = document.getElementById('migrantAllRecordsModal');
        const inc = document.getElementById('mainIncompleteModal');
        if (pw && pw.style.display === 'flex') { closePwModal(); return; }
        if (st && st.style.display === 'flex') { st.style.display = 'none'; return; }
        if (fm && fm.style.display === 'flex') { closeMigrantFormSafely(); return; }
        if (al && al.style.display === 'flex') { closeAllMigrantRecordsModal(); return; }
        if (inc && inc.style.display === 'flex') { closeMainIncompleteModal(); }
    });
}

// ==========================================================
// MAIN DATA INCOMPLETE RECORDS AUDIT (ข้อมูลที่ต้องแก้ไข - รหัส 6115)
// ==========================================================
const MAIN_CHART_AUDIT_FIELDS = [
    { key: 'opd', label: 'OPD / IPD (แผนก)', check: d => !d.opd || d.opd === 'ไม่ระบุ OPD' || d.opd === '-' },
    { key: 'ampRaw', label: 'เขตพื้นที่ (อำเภอ)', check: d => !d.ampRaw || d.ampRaw === '-' },
    { key: 'nation', label: 'สัญชาติ (NATION)' },
    { key: 'classify', label: 'ตำแหน่งวัณโรค (CLASSIFY)' },
    { key: 'group_age_y', label: 'กลุ่มอายุ (AGE_Y)' },
    { key: 'b24_result', label: 'ผลตรวจ HIV / B24 (B24_RESULT)' },
    { key: 'summary', label: 'ผลสรุป B+ / B- (SUMMARY)' },
    { key: 'rx_result', label: 'ผลการรักษา (RX_RESULT)' },
    { key: 'risk_group', label: 'กลุ่มเสี่ยง (RISK_GROUP)' },
    { key: 'risk_type', label: 'ประเภทความเสี่ยง (RISK_TYPE)' },
    { key: 'regis_type', label: 'ประเภทขึ้นทะเบียน (REGIS_TYPE)' },
    { key: 'afb_result', label: 'ผลตรวจเสมหะ (AFB_RESULT)' }
];

function isMissingMainChartVal(v) {
    const s = String(v === null || v === undefined ? '' : v).trim();
    return !s || s === '-' || s === 'ไม่ระบุ' || s.toLowerCase() === 'null' || s.toLowerCase() === 'undefined';
}

function getMainRecordMissingFields(d) {
    const missing = [];
    MAIN_CHART_AUDIT_FIELDS.forEach(f => {
        const isMiss = f.check ? f.check(d) : isMissingMainChartVal(d[f.key]);
        if (isMiss) missing.push({ key: f.key, label: f.label });
    });
    return missing;
}

function openMainIncompleteModal() {
    const modal = document.getElementById('mainIncompleteModal');
    const searchEl = document.getElementById('mainIncompleteSearchInput');
    const filterEl = document.getElementById('mainIncompleteFieldFilter');
    if (searchEl) searchEl.value = '';
    if (filterEl) {
        const sourceRows = (filteredData && filteredData.length > 0) ? filteredData : rawData;
        const fieldCounts = {};
        let totalIncompletePeople = 0;

        MAIN_CHART_AUDIT_FIELDS.forEach(f => { fieldCounts[f.key] = 0; });
        sourceRows.forEach(d => {
            const miss = getMainRecordMissingFields(d);
            if (miss.length > 0) {
                totalIncompletePeople++;
                miss.forEach(m => { fieldCounts[m.key] = (fieldCounts[m.key] || 0) + 1; });
            }
        });

        filterEl.innerHTML = `<option value="all">ทุกกราฟที่ข้อมูลไม่ครบ (${totalIncompletePeople.toLocaleString()} ราย)</option>`;
        MAIN_CHART_AUDIT_FIELDS.forEach(f => {
            const cnt = fieldCounts[f.key] || 0;
            const opt = document.createElement('option');
            opt.value = f.key;
            opt.textContent = `เฉพาะ: ${f.label} (${cnt.toLocaleString()} ราย)`;
            filterEl.appendChild(opt);
        });
        filterEl.value = 'all';
    }
    renderMainIncompleteTable();
    if (modal) {
        modal.style.zIndex = '9990';
        modal.style.display = 'flex';
    }
}

function closeMainIncompleteModal() {
    const modal = document.getElementById('mainIncompleteModal');
    if (modal) modal.style.display = 'none';
}

function renderMainIncompleteTable() {
    const tbody = document.getElementById('mainIncompleteTbody');
    const countLabel = document.getElementById('mainIncompleteCountLabel');
    const searchEl = document.getElementById('mainIncompleteSearchInput');
    const filterEl = document.getElementById('mainIncompleteFieldFilter');
    if (!tbody) return;

    const sourceRows = (filteredData && filteredData.length > 0) ? filteredData : rawData;
    const term = searchEl ? searchEl.value.toLowerCase().trim() : '';
    const fieldFilter = filterEl ? filterEl.value : 'all';

    const audited = sourceRows
        .map(d => ({ d, missing: getMainRecordMissingFields(d) }))
        .filter(item => item.missing.length > 0)
        .filter(({ d, missing }) => {
            if (fieldFilter !== 'all' && !missing.some(m => m.key === fieldFilter)) return false;
            if (term) {
                const hn = String(d.id || '').toLowerCase();
                const pname = String(d.name || '').toLowerCase();
                const missText = missing.map(m => m.label.toLowerCase()).join(' ');
                return hn.includes(term) || pname.includes(term) || missText.includes(term);
            }
            return true;
        });

    if (countLabel) {
        countLabel.textContent = `พบไม่ครบ ${audited.length.toLocaleString()} / ${sourceRows.length.toLocaleString()} ราย`;
    }

    if (sourceRows.length === 0) {
        tbody.innerHTML = '<tr><td colspan="6" style="text-align:center; padding: 28px; color: var(--text-muted); font-weight: 500;">⏳ กำลังโหลดข้อมูล หรือยังไม่มีข้อมูลผู้ป่วยในระบบ</td></tr>';
        return;
    }

    if (audited.length === 0) {
        tbody.innerHTML = '<tr><td colspan="6" style="text-align:center; padding: 28px; color: #34d399; font-weight: 600;">✅ ไม่พบข้อมูลที่บันทึกไม่ครบตามเงื่อนไขที่เลือก</td></tr>';
        return;
    }

    tbody.innerHTML = audited.map(({ d, missing }, idx) => `
        <tr>
            <td style="text-align:center; color: var(--text-muted);">${idx + 1}</td>
            <td><strong>${escapeHtml(d.id || '-')}</strong></td>
            <td>${escapeHtml(d.name || '-')}</td>
            <td>${escapeHtml(d.date || '-')}</td>
            <td style="text-align:center; font-weight:700; color:#fbbf24;">${missing.length} จุด</td>
            <td>
                <div class="missing-tags-wrap">
                    ${missing.map(m => `<span class="missing-field-tag">${escapeHtml(m.label)}</span>`).join('')}
                </div>
            </td>
        </tr>
    `).join('');
}

async function handleSaveMigrantRecord(e) {
    e.preventDefault();
    if (!migrantFormUnlocked) {
        requestOpenMigrantForm();
        return;
    }

    const getVal = id => {
        const el = document.getElementById(id);
        return el ? String(el.value || '').trim() : '';
    };

    const isEditMode = editingMigrantIndex !== null && migrantRawData[editingMigrantIndex];
    const existingRec = isEditMode ? migrantRawData[editingMigrantIndex] : null;
    const autoNum = getVal('migInputAutoNum') || (isEditMode ? existingRec.seq : String(getNextMigrantAutoNum()));
    const dateRx = getVal('migInputDateRx');
    const tno = getVal('migInputTno');
    const hn = getVal('migInputHn');
    const fullName = getVal('migInputName');
    const tbSite = getVal('migInputTbSite');
    const outcome = getVal('migInputOutcome');
    const ward = getVal('migInputWard');
    const nation = getVal('migInputNation');
    const sex = getVal('migInputSex');
    const hiv = getVal('migInputHiv');

    const statusEl = document.getElementById('migrantFormStatus');
    const submitBtn = document.getElementById('submitMigrantFormBtn');

    if (!tno && !hn && !fullName) {
        if (statusEl) {
            statusEl.style.display = 'block';
            statusEl.className = 'sync-banner warning';
            statusEl.innerHTML = '⚠️ กรุณาระบุ <strong>Tno.</strong>, <strong>HN</strong> หรือ <strong>ชื่อ - นามสกุล</strong> อย่างน้อย 1 ช่องก่อนบันทึก';
        }
        return;
    }

    // 1. ข้อมูลส่งเข้า Google Sheet (ตรงตามชื่อหัวคอลัมน์ในชีต Tb_Migrant ทุกฟิลด์)
    const sheetRecord = {
        'Auto_num': autoNum,
        'Date_rx': dateRx,
        'Tno.': tno,
        'HN': hn,
        'Name_Lastname': fullName,
        'Tb_Site': tbSite,
        'Outcome': outcome,
        'Ward': ward,
        'Nation': nation,
        'Sex': sex,
        'Hiv': hiv
    };

    // 2. อัปเดตเข้าแดชบอร์ดทันที
    const localRecord = {
        _sheetRow: existingRec ? existingRec._sheetRow : (migrantRawData.length + 2),
        seq: autoNum,
        date_rx_raw: dateRx,
        date_rx: dateRx ? formatDateValue(dateRx) : '-',
        tno_raw: tno,
        tno: tno || '-',
        hn_raw: hn,
        hn: hn || '-',
        name_raw: fullName,
        name: fullName || '-',
        tb_site_raw: tbSite,
        tb_site: formatMigrantSite(tbSite),
        outcome_raw: outcome,
        outcome: formatMigrantOutcome(outcome),
        ward_raw: ward,
        ward: formatMigrantCleanVal(ward),
        nation_raw: nation,
        nation: formatMigrantCleanVal(nation),
        sex_raw: sex,
        sex: formatMigrantCleanVal(sex),
        hiv_raw: hiv,
        hiv: formatMigrantCleanVal(hiv),
        _hasIdentity: true
    };

    if (isEditMode) {
        migrantRawData[editingMigrantIndex] = localRecord;
    } else {
        migrantRawData.push(localRecord);
    }
    migrantFilteredData = [...migrantRawData];
    updateSummaryCards();
    if (activeDatasetTab === 'migrant') {
        updateMigrantDashboard();
    } else {
        switchDatasetTab('migrant');
    }
    renderAllMigrantRecordsTable();

    // 3. ส่งบันทึกลง Google Sheet (ชีต Tb_Migrant)
    if (submitBtn) submitBtn.disabled = true;

    const apiPayload = isEditMode
        ? {
            action: 'update_migrant',
            sheetName: 'Tb_Migrant',
            rowIndex: existingRec._sheetRow,
            matchKey: {
                'Auto_num': existingRec.seq,
                'Tno.': existingRec.tno_raw !== undefined ? existingRec.tno_raw : existingRec.tno,
                'HN': existingRec.hn_raw !== undefined ? existingRec.hn_raw : existingRec.hn
            },
            record: sheetRecord
        }
        : {
            action: 'add_migrant',
            sheetName: 'Tb_Migrant',
            record: sheetRecord
        };

    if (typeof ensureWebAppUrl === 'function') {
        await ensureWebAppUrl();
    }
    if (GOOGLE_SCRIPT_WEBAPP_URL) {
        if (statusEl) {
            statusEl.style.display = 'block';
            statusEl.className = 'sync-banner syncing';
            statusEl.innerHTML = isEditMode
                ? '⏳ กำลังบันทึกการแก้ไขลงชีต <strong>TB_Migrant</strong> ใน Google Sheet...'
                : '⏳ กำลังบันทึกข้อมูลลงชีต <strong>TB_Migrant</strong> ใน Google Sheet...';
        }
        try {
            let verifiedSaved = false;
            let confirmedRowNum = '';

            try {
                const res = await fetch(GOOGLE_SCRIPT_WEBAPP_URL, {
                    method: 'POST',
                    redirect: 'follow',
                    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                    body: JSON.stringify(apiPayload)
                });

                const rawText = await res.text();
                let result = null;
                try {
                    result = JSON.parse(rawText);
                } catch (parseErr) {
                    throw new Error('Google Apps Script ไม่ได้ตอบกลับเป็น JSON (กรุณาตรวจสอบสิทธิ์ Who has access: Anyone และ URL ลงท้ายด้วย /exec)');
                }

                if (result && result.status === 'error') {
                    throw new Error(result.message || 'Google Apps Script แจ้งข้อผิดพลาด');
                }

                if (result && result.message === 'No rows to add' && result.added === 0) {
                    throw new Error('โค้ด Google Apps Script บน Sheet ยังเป็นเวอร์ชันเก่า! กรุณานำไฟล์ google_apps_script.js ตัวใหม่ไปวางทับ แล้วกด Deploy > Manage deployments > แก้ไข (ไอคอนดินสอ) > เลือก "New version" > Deploy');
                }

                if (isEditMode && (!result || !result.updatedRow)) {
                    throw new Error('Google Sheet ไม่ได้ยืนยันการแก้ไขแถวข้อมูล (กรุณา Deploy โค้ด google_apps_script.js เวอร์ชันใหม่)');
                }

                verifiedSaved = true;
                confirmedRowNum = result && result.updatedRow ? ` (แถวที่ ${result.updatedRow})` : '';
            } catch (corsOrNetErr) {
                // กรณีเบราว์เซอร์บล็อก CORS ของ 302 redirect จาก script.google.com (เช่น Failed to fetch)
                const msg = String(corsOrNetErr && corsOrNetErr.message || '');
                if (!/Failed to fetch|NetworkError|Load failed/i.test(msg)) {
                    throw corsOrNetErr;
                }

                // ส่งแบบ no-cors แล้วอ่านข้อมูลจาก Google Sheet จริงกลับมาตรวจสอบว่าบันทึกสำเร็จหรือไม่
                await fetch(GOOGLE_SCRIPT_WEBAPP_URL, {
                    method: 'POST',
                    mode: 'no-cors',
                    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                    body: JSON.stringify(apiPayload)
                });

                await new Promise(resolve => setTimeout(resolve, 1600));

                // ตรวจสอบข้อมูลล่าสุดในชีต Tb_Migrant โดยตรง
                const verifyRes = await fetch(`https://docs.google.com/spreadsheets/d/${SHEET_ID}/gviz/tq?gid=${SHEET_MIGRANT_GID}&tqx=out:json&_t=${Date.now()}`);
                const verifyText = await verifyRes.text();
                const verifyMatch = verifyText.match(/google\.visualization\.Query\.setResponse\(([\s\S]*)\);?/);
                if (verifyMatch && verifyMatch[1]) {
                    const verifyJson = JSON.parse(verifyMatch[1]);
                    const vCols = (verifyJson.table && verifyJson.table.cols) ? verifyJson.table.cols.map(c => c ? String(c.label || c.id || '').trim().toLowerCase() : '') : [];
                    const vRows = (verifyJson.table && verifyJson.table.rows) ? verifyJson.table.rows : [];
                    const colIdx = (names) => {
                        for (const nm of names) {
                            const i = vCols.indexOf(nm.toLowerCase());
                            if (i !== -1) return i;
                        }
                        return -1;
                    };
                    const cHn = colIdx(['hn', 'dt07_hn']);
                    const cTno = colIdx(['tno.', 'tno', 'tb_no']);
                    const cOut = colIdx(['outcome', 'rx_result']);
                    const cWard = colIdx(['ward', 'opd']);
                    const cNation = colIdx(['nation']);
                    const cSex = colIdx(['sex']);
                    const cHiv = colIdx(['hiv']);
                    const cellStr = (rw, idx) => (idx >= 0 && rw.c && rw.c[idx] && rw.c[idx].v !== null && rw.c[idx].v !== undefined) ? String(rw.c[idx].f !== undefined && rw.c[idx].f !== null ? rw.c[idx].f : rw.c[idx].v).trim() : '';

                    verifiedSaved = vRows.some(rw => {
                        const matchHn = !hn || cellStr(rw, cHn) === hn;
                        const matchTno = !tno || cellStr(rw, cTno) === tno;
                        const matchOut = cellStr(rw, cOut) === outcome;
                        const matchWard = cellStr(rw, cWard) === ward;
                        const matchNat = cellStr(rw, cNation) === nation;
                        const matchSex = cellStr(rw, cSex) === sex;
                        const matchHiv = cellStr(rw, cHiv) === hiv;
                        return matchHn && matchTno && matchOut && matchWard && matchNat && matchSex && matchHiv;
                    });
                }

                if (!verifiedSaved) {
                    throw new Error('ไม่สามารถเชื่อมต่อเพื่อเขียนข้อมูลลง Google Sheet ได้ — กรุณาตรวจสอบใน Apps Script ว่าตั้งค่า Who has access เป็น "ทุกคน (Anyone)" และใช้ URL ที่ลงท้ายด้วย /exec');
                }
            }

            if (statusEl) {
                statusEl.style.display = 'block';
                statusEl.className = 'sync-banner success';
                statusEl.style.color = '#065f46';
                statusEl.style.backgroundColor = 'rgba(16, 185, 129, 0.16)';
                statusEl.innerHTML = isEditMode
                    ? `✅ <strong>แก้ไขข้อมูลผู้ป่วย (${escapeHtml(tno || hn || fullName)}) ในชีต TB_Migrant${confirmedRowNum} เรียบร้อยแล้ว!</strong>`
                    : `✅ <strong>บันทึกข้อมูลผู้ป่วย (${escapeHtml(tno || hn || fullName)}) ลงชีต TB_Migrant เรียบร้อยแล้ว!</strong><br><span style="font-size:12px;">กราฟทั้ง 6 หมวดได้รับการอัปเดตทันที สามารถกรอกรายถัดไปต่อได้เลย</span>`;
            }

            const banner = document.getElementById('migrantStatusBanner');
            if (banner) {
                banner.style.display = 'flex';
                banner.innerHTML = isEditMode
                    ? `<span>✅ อัปเดตข้อมูล (${escapeHtml(tno || hn || fullName)}) ในชีต <strong>TB_Migrant</strong> สำเร็จ</span>`
                    : `<span>✅ บันทึกข้อมูลใหม่ลงชีต <strong>TB_Migrant</strong> สำเร็จ (รวม ${migrantRawData.length.toLocaleString()} ราย)</span>`;
                setTimeout(() => { banner.style.display = 'none'; }, 4000);
            }

            if (!isEditMode) resetMigrantEntryFields();
        } catch (err) {
            console.error('Save Migrant to Google Sheet Error:', err);
            if (statusEl) {
                statusEl.style.display = 'block';
                statusEl.className = 'sync-banner error';
                statusEl.style.color = '#991b1b';
                statusEl.style.backgroundColor = 'rgba(239, 68, 68, 0.14)';
                statusEl.innerHTML = `❌ <strong>ยังไม่ได้บันทึกลง Google Sheet จริง:</strong><br><span style="font-size:12.5px;">${escapeHtml(err.message)}</span>`;
            }
        } finally {
            if (submitBtn) submitBtn.disabled = false;
        }
    } else {
        if (submitBtn) submitBtn.disabled = false;
        if (statusEl) {
            statusEl.style.display = 'block';
            statusEl.className = 'sync-banner warning';
            statusEl.style.color = '#92400e';
            statusEl.innerHTML = `
                ⚠️ <strong>${isEditMode ? 'อัปเดตข้อมูลบนหน้าจอแล้ว' : 'อัปเดตกราฟบนหน้าจอแล้ว'} (${tno || hn || fullName}) แต่ยังไม่ได้เชื่อมต่อ Web App URL</strong><br>
                <span style="font-size:12px;">หากต้องการให้บันทึกลง Google Sheet (ชีต <code>TB_Migrant</code>) ถาวร กรุณานำโค้ด <code>google_apps_script.js</code> เวอร์ชันใหม่ไป Deploy แล้วใส่ Web App URL</span><br>
                <button type="button" id="btnConfigSheetFromMigrantForm" class="btn-configure-sheet" style="margin-top:8px;">⚙️ ตั้งค่าเชื่อมต่อ Google Sheet</button>
            `;
            const cfgBtn = document.getElementById('btnConfigSheetFromMigrantForm');
            if (cfgBtn) {
                cfgBtn.addEventListener('click', () => {
                    closeMigrantFormSafely();
                    if (typeof window.__openSheetSettingsModal === 'function') {
                        window.__openSheetSettingsModal();
                    }
                });
            }
        }
        if (!isEditMode) resetMigrantEntryFields();
    }
}
