// ===== PAGE NAVIGATION =====
let currentData = null;

function goToSummary() {
  // Hide select data page
  document.getElementById('pageSelectData').style.display = 'none';
  
  // Show summary page
  document.getElementById('pageSummary').style.display = 'block';
  
  console.log('Navigated to Summary page with data:', currentData);
}

function checkLoadedData() {
  // Always show Select Data page on load/refresh
  document.getElementById('pageSelectData').style.display = 'flex';
  document.getElementById('pageSummary').style.display = 'none';
  
  console.log('Initialized - showing Select Data page');
}

// ===== CSV Parser =====
console.log("NEW SEARCH VERSION");
function parseCSV(text) {
  // Strip UTF-8 BOM if present
  if (text.startsWith('\ufeff')) {
    text = text.substring(1);
  }

  // Auto-detect separator
  let sep = ',';
  if (text.includes('Step;TestName')) {
    sep = ';';
  } else if (text.includes('Step\tTestName')) {
    sep = '\t';
  }

  const records = [];
  let rec = {}, tests = [], inData = false;
  for (const raw of text.split('\n')) {
    const line = raw.replace(/\r/, '');
    if (!line.trim()) continue;
    const cols = line.split(sep);
    if (cols[0].trim() === 'END') {
      if (Object.keys(rec).length) { rec.tests = tests; records.push(rec); }
      rec = {}; tests = []; inData = false; continue;
    }
    if (cols[0].trim() === 'Step' && cols.length > 1 && cols[1].trim() === 'TestName') { inData = true; continue; }
    if (inData && cols.length >= 8) {
      const lo = cols[3]?.trim() ? parseFloat(cols[3]) : null;
      const data = cols[4]?.trim() ? parseFloat(cols[4]) : null;
      const up = cols[5]?.trim() ? parseFloat(cols[5]) : null;
      if (data !== null && !isNaN(data)) {
        tests.push({ step: cols[0].trim(), name: cols[1].trim(), critical: cols[2]?.trim()||'',
          lo, data, up, unit: cols[6]?.trim()||'', judge: cols[7]?.trim()||'', retry: parseInt(cols[8])||0 });
      }
    } else if (!inData) { rec[cols[0].trim()] = cols.slice(1).join(sep).trim(); }
  }
  return records;
}

function calcCpk(values, lo, up) {
  if (values.length < 1 || lo == null || up == null || lo === up) return null;
  const n = values.length, mean = values.reduce((a,b)=>a+b,0)/n;
  if (n === 1) {
    return { mean, sd: null, cp: null, cpk: null, n };
  }
  const sd = Math.sqrt(values.reduce((a,b)=>a+(b-mean)**2,0)/(n-1));
  if (sd === 0) return { mean, sd:0, cp:Infinity, cpk:Infinity, n };
  return { mean, sd, cp:(up-lo)/(6*sd), cpk:Math.min((up-mean)/(3*sd),(mean-lo)/(3*sd)), n };
}

function getStatus(cpk) {
  if (cpk === null || cpk === undefined) return 'N/A';
  if (cpk === Infinity) return 'PERFECT';
  if (cpk < 1.0) return 'DANGER';
  if (cpk < 1.33) return 'WARNING';
  if (cpk < 1.67) return 'OK';
  return 'GOOD';
}

// ===== Translations =====
const translations = {
  th: {
    title: "📊 เครื่องมือวิเคราะห์ CPK บอร์ด ECU",
    subtitle: "กราฟกระจาย & การวิเคราะห์ CP/CPK — การทดสอบการผลิตของ Aisin",
    upload_title: "วางไฟล์ CSV หรือ Excel ที่นี่หรือคลิกเพื่อเลือก",
    upload_desc: "รองรับไฟล์ข้อมูลการทดสอบ ECU บอร์ด ทั้งแบบ CSV และ Excel (.xlsx, .xls)",
    select_file: "เลือกไฟล์",
    summary: "📋 สรุป",
    cpk_results: "🔬 ผลลัพธ์ CP / CPK",
    filter_sort: "🔍 กรอง & เรียงลำดับ",
    reset: "↺ รีเซ็ต",
    export_csv: "📥 ส่งออก CSV",
    export_excel: "📥 ส่งออก Excel (ทั้งหมด)",
    search_test: "🔎 ค้นหาชื่อทดสอบ",
    search_placeholder: "พิมพ์เพื่อค้นหา...",
    sort_by: "⬆⬇ เรียงตาม",
    judge_result: "⚖ ผลลัพธ์การตรวจสอบ",
    judge_all: "ทั้งหมด",
    judge_has_ng: "มีตัวอย่าง NG",
    judge_all_ok: "ทั้งหมด OK",
    col_step: "ขั้นตอน",
    col_name: "ชื่อทดสอบ",
    col_min: "น้อยสุด",
    col_max: "มากสุด",
    col_mean: "ค่าเฉลี่ย",
    col_sd: "ส่วนเบี่ยงเบน",
    col_lo: "ขีดจำกัดล่าง",
    col_up: "ขีดจำกัดบน",
    col_cp: "Cp",
    col_cpk: "Cpk",
    col_status: "สถานะ",
    col_hist: "ฮิสโตแกรม",
    col_chart: "กราฟ",
    col_scatter: "กราฟกระจาย",
    wave: "📈 Wave",
    close: "✕ ปิด",
    chart_title: "กราฟกระจาย",
    no_matching_results: "ไม่พบผลลัพธ์ที่ตรงกัน",
    upload_no_data: "⚠️ ไม่พบข้อมูลการทดสอบในไฟล์ที่อัปโหลด",
    upload_success: "✅ โหลดสำเร็จ {fileCount} ไฟล์ — วิเคราะห์ข้อมูลทั้งหมด {recordCount} รายการ",
    xlsx_not_loaded: "ไม่สามารถอ่านไฟล์ Excel ได้ เนื่องจากไม่มีไลบรารี XLSX",
    read_error: "เกิดข้อผิดพลาดในการอ่านไฟล์ {fileName}: ",
    read_failed: "ไม่สามารถอ่านไฟล์ {fileName} ได้",
    units_tested: "บอร์ดที่ทดสอบ",
    stat_ok: "OK Work",
    stat_ng: "NG Items",
    yield_rate: "อัตราส่วนผ่าน (Yield)",
    test_items: "หัวข้อทดสอบทั้งหมด",
    ng_items: "หัวข้อที่พบ NG",
    sort_cpk_asc: "CPK ↑ (ต่ำ → สูง)",
    sort_cpk_desc: "CPK ↓ (สูง → ต่ำ)",
    sort_name_asc: "ชื่อ A → Z",
    sort_name_desc: "ชื่อ Z → A",
    sort_n_desc: "N ↓ (จำนวนตัวอย่างมากที่สุด)",
    sort_n_asc: "N ↑ (จำนวนตัวอย่างน้อยที่สุด)",
    sort_mean_asc: "ค่าเฉลี่ย ↑",
    sort_mean_desc: "ค่าเฉลี่ย ↓",
    sample_num: "ลำดับตัวอย่าง (#)",
    col_value: "ค่าที่วัดได้",
    samples_n: "จำนวนตัวอย่าง (N)",
    col_unit: "หน่วย",
    serial_no: "หมายเลขซีเรียล (Serial No.)",
    judge: "ผลตัดสิน",
    results: "ผลลัพธ์"
  },
  en: {
    title: "📊 ECU Board CPK Analyzer",
    subtitle: "Scatter Plots & CP/CPK Analysis — Aisin Production Testing",
    upload_title: "Drop CSV or Excel files here or click to select",
    upload_desc: "Supports ECU Board test data files in both CSV and Excel (.xlsx, .xls) formats",
    select_file: "Select Files",
    summary: "📋 Summary",
    cpk_results: "🔬 CP / CPK Results",
    filter_sort: "🔍 Filter & Sort",
    reset: "↺ Reset",
    export_csv: "📥 Export CSV",
    export_excel: "📥 Export Excel (All)",
    search_test: "🔎 Search",
    search_placeholder: "Type to search...",
    sort_by: "⬆⬇ Sort By",
    judge_result: "⚖ Inspection Result",
    judge_all: "All",
    judge_has_ng: "Has NG Samples",
    judge_all_ok: "All OK",
    col_step: "Step",
    col_name: "Test Name",
    col_min: "Min",
    col_max: "Max",
    col_mean: "Average",
    col_sd: "Std Dev",
    col_lo: "Lo Limit",
    col_up: "Up Limit",
    col_cp: "Cp",
    col_cpk: "Cpk",
    col_status: "Status",
    col_hist: "Histogram",
    col_chart: "Chart",
    col_scatter: "Scatter",
    wave: "📈 Wave",
    close: "✕ Close",
    chart_title: "Scatter Plot",
    no_matching_results: "No matching results",
    upload_no_data: "⚠️ No test data found in the uploaded files",
    upload_success: "✅ Loaded {fileCount} files successfully — analyzed {recordCount} total records",
    xlsx_not_loaded: "Cannot read Excel files because the XLSX library is not loaded",
    read_error: "Error processing file {fileName}: ",
    read_failed: "Failed to read file {fileName}",
    units_tested: "Units Tested",
    stat_ok: "OK Work",
    stat_ng: "NG Items",
    yield_rate: "Yield Rate",
    test_items: "Test Items",
    ng_items: "NG Items",
    sort_cpk_asc: "CPK ↑ (Low → High)",
    sort_cpk_desc: "CPK ↓ (High → Low)",
    sort_name_asc: "Name A → Z",
    sort_name_desc: "Name Z → A",
    sort_n_desc: "N ↓ (Max Samples)",
    sort_n_asc: "N ↑ (Min Samples)",
    sort_mean_asc: "Mean ↑",
    sort_mean_desc: "Mean ↓",
    sample_num: "Sample #",
    col_value: "Value",
    samples_n: "Samples (N)",
    col_unit: "Unit",
    serial_no: "Serial No.",
    judge: "Judge",
    results: "results"
  },
  jp: {
    title: "📊 ECU基板 CPK解析ツール",
    subtitle: "散布図 ＆ CP/CPK 解析 — アイシン生産試験データ",
    upload_title: "ここにCSVまたはExcelファイルをドロップするか、クリックして選択してください",
    upload_desc: "ECU基板テストデータ（CSVおよびExcel .xlsx, .xls）に対応しています",
    select_file: "ファイルを選択",
    summary: "📋 要約",
    cpk_results: "🔬 CP / CPK 解析結果",
    filter_sort: "🔍 フィルターとソート",
    reset: "↺ リセット",
    export_csv: "📥 CSVエクスポート",
    export_excel: "📥 Excelエクスポート (全データ)",
    search_test: "🔎 試験項目検索",
    search_placeholder: "検索キーワードを入力...",
    sort_by: "⬆⬇ 並び替え",
    judge_result: "⚖ 判定結果",
    judge_all: "すべて",
    judge_has_ng: "NGサンプルあり",
    judge_all_ok: "すべてOK",
    col_step: "工程/ステップ",
    col_name: "試験項目名",
    col_min: "最小値",
    col_max: "最大値",
    col_mean: "平均値",
    col_sd: "標準偏差",
    col_lo: "下限値 (LSL)",
    col_up: "上限値 (USL)",
    col_cp: "Cp",
    col_cpk: "Cpk",
    col_status: "判定/状態",
    col_hist: "ヒストグラム",
    col_chart: "グラフ",
    col_scatter: "散布図",
    wave: "📈 グラフ",
    close: "✕ 閉じる",
    chart_title: "散布図",
    no_matching_results: "該当するデータが見つかりません",
    upload_no_data: "⚠️ アップロードされたファイルに有効なテストデータが見つかりません",
    upload_success: "✅ {fileCount} 個のファイルを読み込みました — 全 {recordCount} 件のレコードを解析完了",
    xlsx_not_loaded: "XLSXライブラリが読み込まれていないため、Excelファイルを読み込めません",
    read_error: "ファイル {fileName} の読み込みエラー: ",
    read_failed: "ファイル {fileName} の読み込みに失敗しました",
    units_tested: "試験数",
    stat_ok: "OK Work",
    stat_ng: "NG Items",
    yield_rate: "良品率 (Yield)",
    test_items: "試験項目数",
    ng_items: "NG項目数",
    sort_cpk_asc: "CPK ↑ (低 → 高)",
    sort_cpk_desc: "CPK ↓ (高 → 低)",
    sort_name_asc: "項目名 A → Z",
    sort_name_desc: "項目名 Z → A",
    sort_n_desc: "サンプル数 N ↓ (多 → 少)",
    sort_n_asc: "サンプル数 N ↑ (少 → 多)",
    sort_mean_asc: "平均値 ↑",
    sort_mean_desc: "平均値 ↓",
    sample_num: "サンプル番号 (#)",
    col_value: "測定値",
    samples_n: "サンプル数 (N)",
    col_unit: "単位",
    serial_no: "シリアル番号",
    judge: "判定",
    results: "件"
  }
};

// ===== Globals =====
let allCpkRows = [], chartInstance = null, allTestAgg = {};
let currentLang = localStorage.getItem('lang') || 'en';
let globalRecords = [];
let activeTestName = null;
let activeChartMode = 'scatter';

function t(key) {
  return translations[currentLang]?.[key] || translations['en']?.[key] || key;
}

function changeLanguage(lang) {
  currentLang = lang;
  localStorage.setItem('lang', lang);

  const select = document.getElementById('langSelect');
  if (select) select.value = lang;

  document.querySelectorAll('[data-translate]').forEach(el => {
    const key = el.getAttribute('data-translate');
    el.innerHTML = t(key);
  });

  document.querySelectorAll('[data-translate-placeholder]').forEach(el => {
    const key = el.getAttribute('data-translate-placeholder');
    el.placeholder = t(key);
  });

  if (globalRecords && globalRecords.length > 0) {
    const agg = processRecords(globalRecords);
    showSummary(globalRecords, agg);
    showCpkTable(agg);
  }

  if (activeTestName) {
    showWave(activeTestName);
  }
}

function toggleTheme() {
  const html = document.documentElement;
  const current = html.getAttribute('data-theme') || 'dark';
  const newTheme = current === 'dark' ? 'light' : 'dark';
  html.setAttribute('data-theme', newTheme);
  localStorage.setItem('theme', newTheme);
  const btn = document.getElementById('themeToggle');
  if (btn) {
    btn.textContent = newTheme === 'dark' ? '🌙' : '☀️';
  }
}

function initTheme() {
  const stored = localStorage.getItem('theme') || 'dark';
  document.documentElement.setAttribute('data-theme', stored);
  const btn = document.getElementById('themeToggle');
  if (btn) {
    btn.textContent = stored === 'dark' ? '🌙' : '☀️';
  }
}

// ===== Aggregate per Item =====
function processRecords(records) {
  const agg = {};

  for (let i = 0; i < records.length; i++) {

    const r = records[i];
    const serial = r['SerialNo.'] || `Unit-${i+1}`;

    for (const t of (r.tests || [])) {

      // ใช้ Step + Name เป็น key
      const key = `${t.step}__${t.name}`;

      if (!agg[key]) {
        agg[key] = {
          displayName: t.name,
          samples: [],
          lo: t.lo,
          up: t.up,
          unit: t.unit,
          step: t.step,
          critical: t.critical,
          judges: []
        };
      }

      agg[key].samples.push({
        value: t.data,
        serial,
        index: i + 1,
        judge: t.judge,
        recordDate: r['Date'] || null
      });

      agg[key].judges.push(t.judge);

      if (t.lo != null) agg[key].lo = t.lo;
      if (t.up != null) agg[key].up = t.up;
    }
  }

  return agg;
}

function showSummary(records, agg) {
  document.getElementById('summarySection').classList.remove('hidden');
  const total = records.length, ok = records.filter(r=>r.Result?.includes('OK')).length;
  const ng = total - ok, yld = total?(ok/total*100).toFixed(1):0;
  let ngItems = 0;
  for (const k in agg) if (agg[k].judges.some(j=>j==='NG')) ngItems++;
  let ngUnits = 0;
  for (const k in agg) {
    const lo = agg[k].lo;
    const up = agg[k].up;
    ngUnits += agg[k].samples.filter(s => {
      if (lo != null && s.value < lo) return true;
      if (up != null && s.value > up) return true;
      return false;
    }).length;
  }
  document.getElementById('statsGrid').innerHTML = [
    {l:t('units_tested'),v:total,c:'ok'},{l:t('stat_ok'),v:ok,c:'ok'},{l:t('stat_ng'),v:ng,c:ng?'bad':'ok'},
    {l:t('yield_rate'),v:yld+'%',c:yld>=99?'ok':'warn'},{l:t('test_items'),v:Object.keys(agg).length,c:'ok'},{l:'NG Items',v:ngUnits,c:ngUnits?'bad':'ok'}
  ].map(s=>`<div class="stat-card"><div class="label">${s.l}</div><div class="value ${s.c}">${s.v}</div></div>`).join('');
}

function showCpkTable(agg) {
  document.getElementById('cpkSection').classList.remove('hidden');

  allCpkRows = [];
  allTestAgg = agg;

  for (const key in agg) {

    const info = agg[key];
    const vals = info.samples.map(s => s.value);

    const result = calcCpk(vals, info.lo, info.up);

    const row = {
    name: info.displayName,
    step: info.step,
    unit: info.unit,
    lo: info.lo,
    up: info.up,
    min: vals.length ? Math.min(...vals) : null,
    max: vals.length ? Math.max(...vals) : null,
    mean: null,
    sd: null,
    cp: null,
    cpk: null,
    result: 'NO DATA'
  };

    if (result) {
      Object.assign(row, result);
    }

    allCpkRows.push(row);
  }

  filterTable();
}

function filterTable() {
  const sortVal = document.getElementById('sortSelect')?.value || 'cpk-asc';
  const judgeVal = document.getElementById('judgeFilter')?.value || 'all';
  const search = document.getElementById('searchInput')?.value.toLowerCase() || '';

  const filteredRows = allCpkRows.filter(r => {
    const searchText = JSON.stringify(r).toLowerCase();

  	if (search) {
  const searchText = JSON.stringify(r).toLowerCase();

  if (!searchText.includes(search)) return false;
}
    
    if (judgeVal === 'hasNG') {
      return allTestAgg[r.name]?.judges.some(j => j === 'NG');
    } else if (judgeVal === 'allOK') {
      return !allTestAgg[r.name]?.judges.some(j => j === 'NG');
    }
    return true;
  });

  filteredRows.sort((a, b) => {
    if (sortVal === 'cpk-asc') {
      const valA = a.cpk === null || a.cpk === undefined ? 9999 : (a.cpk === Infinity ? 9999 : a.cpk);
      const valB = b.cpk === null || b.cpk === undefined ? 9999 : (b.cpk === Infinity ? 9999 : b.cpk);
      return valA - valB;
    } else if (sortVal === 'cpk-desc') {
      const valA = a.cpk === null || a.cpk === undefined ? -9999 : (a.cpk === Infinity ? 9999 : a.cpk);
      const valB = b.cpk === null || b.cpk === undefined ? -9999 : (b.cpk === Infinity ? 9999 : b.cpk);
      return valB - valA;
    } else if (sortVal === 'name-asc') {
      return a.name.localeCompare(b.name);
    } else if (sortVal === 'name-desc') {
      return b.name.localeCompare(a.name);
    } else if (sortVal === 'n-desc') {
      return b.n - a.n;
    } else if (sortVal === 'n-asc') {
      return a.n - b.n;
    } else if (sortVal === 'mean-asc') {
      return a.mean - b.mean;
    } else if (sortVal === 'mean-desc') {
      return b.mean - a.mean;
    }
    return 0;
  });

  let html = '';
  for (const r of filteredRows) {
  const st = getStatus(r.cpk);

  const cpStr = r.cp===Infinity?'∞':(r.cp != null ? r.cp.toFixed(3) : '-');
  const cpkStr = r.cpk===Infinity?'∞':(r.cpk != null ? r.cpk.toFixed(3) : '-');
  const sdStr = r.sd != null ? r.sd.toFixed(6) : '-';

  // Check if any sample is outside the limits and count NG units
  const key = `${r.step}__${r.name}`;
  const samples = allTestAgg[key]?.samples || [];
  const ngSamples = samples.filter((s, i) => {
    if (r.lo != null && s.value < r.lo) return true;
    if (r.up != null && s.value > r.up) return true;
    return false;
  });
  const hasOutOfSpec = ngSamples.length > 0;
  const ngCount = ngSamples.length;

  const testNameStyle = hasOutOfSpec ? 'style="color:#ef4444"' : '';

  html += `<tr>
    <td>${r.step}</td>
    <td ${testNameStyle}><strong>${r.name}</strong></td>
    <td>${r.min != null ? r.min.toFixed(4) : '-'}</td>
    <td>${r.max != null ? r.max.toFixed(4) : '-'}</td>
    <td>${r.mean != null ? r.mean.toFixed(4) : '-'}</td>
    <td>${sdStr}</td>
    <td>${r.lo != null ? r.lo : '-'}</td>
    <td>${r.up != null ? r.up : '-'}</td>
    <td>${cpStr}</td>
    <td><strong>${cpkStr}</strong></td>
    <td><span class="status-badge status-${st}">${st}</span></td>
    <td style="text-align:center;">${ngCount > 0 ? `<span style="color:#ef4444;font-weight:bold;">${ngCount}</span>` : '0'}</td>
    <td style="text-align:center;"><button class="btn-chart" onclick="showWave('${r.name.replace(/'/g, "\\'")}', 'scatter')">Chart</button></td>
  </tr>`;
}
  document.getElementById('cpkBody').innerHTML = html || `<tr><td colspan="13" style="text-align:center;color:#64748b">${t('no_matching_results')}</td></tr>`;
  
  const resultCountEl = document.getElementById('resultCount');
  if (resultCountEl) {
    resultCountEl.textContent = `${filteredRows.length} ${t('results')}`;
  }

  console.log('filterTable: table updated, rows =', filteredRows.length);
}

// Time-based Chart Rendering
let timeChartInstance = null;

function parseSerialTime(serial, recordDate) {
  // Try to extract time from serial number or use record Date field
  // CSV has Date field: Date,2024/08/13,08:59:24
  try {
    // First try to use the Date field from the CSV record
    if (recordDate) {
      // Parse format: "2024/08/13,08:59:24"
      const parts = recordDate.split(',');
      if (parts.length >= 2) {
        const datePart = parts[0].trim(); // "2024/08/13"
        const timePart = parts[1].trim(); // "08:59:24"
        
        const [year, month, day] = datePart.split('/').map(Number);
        const [hour, minute, second] = timePart.split(':').map(Number);
        
        const date = new Date(year, month - 1, day, hour, minute, second);
        if (!isNaN(date.getTime())) {
          return date;
        }
      }
    }
    
    // Fallback: try to parse from serial number
    // Format example: 3520240708000673
    // Format: XXXXYYMMDDHHMMSSXXX (4-digit prefix + timestamp)
    const serialStr = String(serial);
    if (serialStr.length >= 15) {
      // Parse after 4-digit prefix: YYMMDDHHMMSS
      const year = 2000 + parseInt(serialStr.substring(4, 6));
      const month = parseInt(serialStr.substring(6, 8)) - 1;
      const day = parseInt(serialStr.substring(8, 10));
      const hour = parseInt(serialStr.substring(10, 12));
      const minute = parseInt(serialStr.substring(12, 14));
      const second = serialStr.length >= 16 ? parseInt(serialStr.substring(14, 16)) : 0;
      
      const date = new Date(year, month, day, hour, minute, second);
      if (!isNaN(date.getTime())) {
        return date;
      }
    }
  } catch (e) {
    console.warn('Failed to parse serial time:', serial, e);
  }
  return null;
}

function getShift(date) {
  if (!date) return 'Unknown';
  const hour = date.getHours();
  const minute = date.getMinutes();
  const timeInMinutes = hour * 60 + minute;
  
  // Day shift: 08:00-20:15 (480 to 1215 minutes)
  // Night shift: 20:00-07:55 (1200 to 475 minutes, wraps around)
  const dayShiftStart = 8 * 60; // 08:00 = 480 minutes
  const dayShiftEnd = 20 * 60 + 15; // 20:15 = 1215 minutes
  const nightShiftStart = 20 * 60; // 20:00 = 1200 minutes
  const nightShiftEnd = 7 * 60 + 55; // 07:55 = 475 minutes
  
  if (timeInMinutes >= dayShiftStart && timeInMinutes < dayShiftEnd) {
    return 'Day';
  } else if (timeInMinutes >= nightShiftStart || timeInMinutes < nightShiftEnd) {
    return 'Night';
  } else {
    return 'Unknown';
  }
}

function renderTimeChart(testName, info) {
  const samples = info.samples;
  const timeData = [];
  const dayShiftData = [];
  const nightShiftData = [];
  const outOfSpecData = [];
  
  // Get a reference date (today) for normalizing timestamps
  const refDate = new Date();
  refDate.setHours(0, 0, 0, 0);
  
  samples.forEach((s, i) => {
    const date = parseSerialTime(s.serial, s.recordDate);
    if (date) {
      const shift = getShift(date);
      
      // Normalize timestamp to reference date (keep only time portion)
      const normalizedDate = new Date(refDate);
      normalizedDate.setHours(date.getHours(), date.getMinutes(), date.getSeconds(), date.getMilliseconds());
      
      // Check if value is out of spec
      const isOOS = (info.lo != null && s.value < info.lo) || (info.up != null && s.value > info.up);
      
      timeData.push({
        x: normalizedDate,
        y: s.value,
        serial: s.serial,
        index: i + 1,
        shift: shift
      });
      
      if (isOOS) {
        outOfSpecData.push({ x: normalizedDate, y: s.value, serial: s.serial, index: i + 1 });
      } else if (shift === 'Day') {
        dayShiftData.push({ x: normalizedDate, y: s.value, serial: s.serial, index: i + 1 });
      } else {
        nightShiftData.push({ x: normalizedDate, y: s.value, serial: s.serial, index: i + 1 });
      }
    }
  });
  
  // Sort by time
  timeData.sort((a, b) => a.x - b.x);
  dayShiftData.sort((a, b) => a.x - b.x);
  nightShiftData.sort((a, b) => a.x - b.x);
  outOfSpecData.sort((a, b) => a.x - b.x);
  
  // Update title
  document.getElementById('timeChartTitle').textContent = `📈 ${testName} - Time-based`;
  
  // Update info
  document.getElementById('timeChartInfo').innerHTML = [
    {l:'Total Samples',v:timeData.length},
    {l:'Day Shift (08:00-20:15)',v:dayShiftData.length},
    {l:'Night Shift (20:00-07:55)',v:nightShiftData.length},
    {l:'Out of Spec',v:outOfSpecData.length},
  ].map(s=>`<div class="ci"><div class="cl">${s.l}</div><div class="cv">${s.v}</div></div>`).join('');
  
  // Destroy previous chart
  if (timeChartInstance) timeChartInstance.destroy();
  
  const ctx = document.getElementById('timeChart').getContext('2d');
  
  const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
  const gridColor = isDark ? '#1e2035' : '#cbd5e1';
  const tickColor = isDark ? '#94a3b8' : '#475569';
  
  // Build datasets
  const datasets = [
    {
      label: 'Day Shift (08:00-20:15)',
      data: dayShiftData,
      backgroundColor: '#34d399',
      borderColor: '#34d399',
      pointRadius: 4,
      pointHoverRadius: 6
    },
    {
      label: 'Night Shift (20:00-07:55)',
      data: nightShiftData,
      backgroundColor: '#f472b6',
      borderColor: '#f472b6',
      pointRadius: 4,
      pointHoverRadius: 6
    }
  ];
  
  // Add out of spec dataset if there are any
  if (outOfSpecData.length > 0) {
    datasets.push({
      label: 'Out of Spec',
      data: outOfSpecData,
      backgroundColor: '#ef4444',
      borderColor: '#ef4444',
      pointRadius: 5,
      pointHoverRadius: 7
    });
  }
  
  // Add limit lines if limits exist (matching Wave scatter chart style)
  if (info.lo != null) {
    datasets.push({
      label: 'Lower Limit',
      data: [{ x: refDate, y: info.lo }, { x: new Date(refDate.getTime() + 24 * 60 * 60 * 1000), y: info.lo }],
      type: 'line',
      borderColor: '#f87171',
      borderDash: [6, 3],
      borderWidth: 2,
      pointRadius: 0,
      fill: false,
      tension: 0
    });
  }
  
  if (info.up != null) {
    datasets.push({
      label: 'Upper Limit',
      data: [{ x: refDate, y: info.up }, { x: new Date(refDate.getTime() + 24 * 60 * 60 * 1000), y: info.up }],
      type: 'line',
      borderColor: '#f87171',
      borderDash: [6, 3],
      borderWidth: 2,
      pointRadius: 0,
      fill: false,
      tension: 0
    });
  }
  
  timeChartInstance = new Chart(ctx, {
    type: 'scatter',
    data: {
      datasets: datasets
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          labels: { color: tickColor }
        },
        tooltip: {
          callbacks: {
            label: (tooltipCtx) => {
              const dataset = tooltipCtx.dataset;
              const data = dataset.data[tooltipCtx.dataIndex];
              const timeStr = data.x.toLocaleString();
              return `${dataset.label}: ${data.y.toFixed(4)} (${timeStr})`;
            }
          }
        }
      },
      scales: {
        x: {
          type: 'time',
          time: {
            unit: 'hour',
            displayFormats: {
              hour: 'HH:mm'
            },
            min: new Date().setHours(0, 0, 0, 0),
            max: new Date().setHours(23, 59, 59, 999)
          },
          title: {
            display: true,
            text: 'Time (24hr)',
            color: tickColor
          },
          grid: { color: gridColor },
          ticks: { color: tickColor }
        },
        y: {
          title: {
            display: true,
            text: 'Value',
            color: tickColor
          },
          grid: { color: gridColor },
          ticks: { color: tickColor }
        }
      }
    }
  });
}

// Inline histograms removed in favor of large interactive histogram view

// ===== Per-Item Detail with Scatter =====
function switchChartMode(mode) {
  if (!activeTestName) return;
  activeChartMode = mode;
  showWave(activeTestName, mode);
}

function showWave(testName, chartMode) {
  try {
    if (chartMode) {
      activeChartMode = chartMode;
    }
    activeTestName = testName;
    const section = document.getElementById('chartSection');
    section.classList.remove('hidden');
    section.scrollIntoView({ behavior:'smooth' });

    const info = Object.values(allTestAgg).find(x => x.displayName === testName);
    if (!info) {
      console.warn("showWave: test aggregated info not found for:", testName);
      return;
    }

    const vals = info.samples.map(s => s.value);
    const result = calcCpk(vals, info.lo, info.up);
    const st = result ? getStatus(result.cpk) : 'N/A';

    const min = Math.min(...vals), max = Math.max(...vals);
    
    // Update header and active tabs
    document.getElementById('chartTitle').textContent = `📈 ${testName}`;
    
    const tabScatter = document.getElementById('tabScatter');
    const tabHist = document.getElementById('tabHist');
    if (tabScatter && tabHist) {
      if (activeChartMode === 'histogram') {
        tabScatter.classList.remove('active');
        tabHist.classList.add('active');
      } else {
        tabScatter.classList.add('active');
        tabHist.classList.remove('active');
      }
    }

    document.getElementById('chartInfo').innerHTML = [
      {l:t('samples_n'),v:vals.length},{l:t('col_mean'),v:result?result.mean.toFixed(4):'N/A'},
      {l:t('col_sd'),v:result && result.sd != null ? result.sd.toFixed(6) : '-'},{l:t('col_min'),v:min.toFixed(4)},{l:t('col_max'),v:max.toFixed(4)},
      {l:t('col_lo'),v:info.lo??'N/A'},{l:t('col_up'),v:info.up??'N/A'},{l:t('col_unit'),v:info.unit||'-'},
      {l:t('col_cp'),v:result?(result.cp===Infinity?'∞':(result.cp != null ? result.cp.toFixed(3) : '-')):'N/A'},
      {l:t('col_cpk'),v:result?(result.cpk===Infinity?'∞':(result.cpk != null ? result.cpk.toFixed(3) : '-')):'N/A'},
      {l:t('col_status'),v:st},
    ].map(s=>`<div class="ci"><div class="cl">${s.l}</div><div class="cv">${s.v}</div></div>`).join('');

    // Serial list
    let tableHtml = `<div class="sample-table"><table><thead><tr><th>#</th><th>${t('serial_no')}</th><th>Date</th><th>Time</th><th>${t('col_value')}</th><th>${t('judge')}</th></tr></thead><tbody>`;
    info.samples.forEach((s,i) => {
      const isNG = s.judge === 'NG';
      const oor = (info.lo!=null && s.value<info.lo) || (info.up!=null && s.value>info.up);
      const cls = isNG || oor ? 'style="color:#f87171"' : '';
      
      // Parse date and time from serial or record Date field
      const dateObj = parseSerialTime(s.serial, s.recordDate);
      let dateStr = '-';
      let timeStr = '-';
      if (dateObj) {
        dateStr = dateObj.toLocaleDateString('th-TH', { year: 'numeric', month: '2-digit', day: '2-digit' });
        timeStr = dateObj.toLocaleTimeString('th-TH', { hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false });
      }
      
      tableHtml += `<tr ${cls}><td>${i+1}</td><td>${s.serial}</td><td>${dateStr}</td><td>${timeStr}</td><td>${s.value.toFixed(6)}</td><td>${s.judge}</td></tr>`;
    });
    tableHtml += '</tbody></table></div>';
    document.getElementById('sampleTable').innerHTML = tableHtml;

    // Time-based Chart
    renderTimeChart(testName, info);

    // Chart
    if (chartInstance) chartInstance.destroy();
    const ctx = document.getElementById('scatterChart').getContext('2d');

    const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
    const gridColor = isDark ? '#1e2035' : '#cbd5e1';
    const tickColor = isDark ? '#94a3b8' : '#475569';

    if (activeChartMode === 'histogram') {
      // Histogram calculations
      const n = vals.length;
      const numBins = Math.min(15, Math.max(5, Math.ceil(Math.sqrt(n))));
      const minVal = Math.min(...vals);
      const maxVal = Math.max(...vals);
      let range = maxVal - minVal;
      if (range === 0) range = 1e-9;
      const binWidth = range / numBins;

      const bins = Array(numBins).fill(0);
      const binLabels = [];
      const binBoundaries = [];

      for (let i = 0; i <= numBins; i++) {
        binBoundaries.push(minVal + i * binWidth);
      }

      for (let i = 0; i < numBins; i++) {
        const start = binBoundaries[i];
        const end = binBoundaries[i+1];
        binLabels.push(`[${start.toFixed(4)}, ${end.toFixed(4)}${i === numBins - 1 ? ']' : ')'}`);
      }

      vals.forEach(val => {
        let placed = false;
        for (let i = 0; i < numBins; i++) {
          const start = binBoundaries[i];
          const end = binBoundaries[i+1];
          if (val >= start && val < end) {
            bins[i]++;
            placed = true;
            break;
          }
        }
        if (!placed && val >= binBoundaries[numBins]) {
          bins[numBins - 1]++;
        }
      });

      chartInstance = new Chart(ctx, {
        type: 'bar',
        data: {
          labels: binLabels,
          datasets: [{
            label: t('col_hist'),
            data: bins,
            backgroundColor: 'rgba(124, 58, 237, 0.4)',
            borderColor: '#a78bfa',
            borderWidth: 1.5,
            barPercentage: 1.0,
            categoryPercentage: 1.0
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          layout: {
            padding: { top: 25 }
          },
          plugins: {
            legend: { labels: { color: tickColor } },
            tooltip: {
              callbacks: {
                label: (tooltipCtx) => `Count: ${tooltipCtx.parsed.y}`
              }
            }
          },
          scales: {
            x: {
              title: { display: true, text: t('col_value'), color: tickColor },
              grid: { color: gridColor },
              ticks: { color: tickColor }
            },
            y: {
              title: { display: true, text: `${t('samples_n')} (Freq)`, color: tickColor },
              grid: { color: gridColor },
              ticks: { color: tickColor, stepSize: 1 }
            }
          }
        },
        plugins: [{
          id: 'verticalLines',
          afterDraw: (chart) => {
            if (!chart.chartArea) return;
            const { ctx: drawCtx, chartArea: { top, bottom } } = chart;
            const xScale = chart.scales.x;
            if (!xScale || !xScale.ticks || xScale.ticks.length === 0) return;

            const x0 = xScale.getPixelForValue(binLabels[0]);
            const xLast = xScale.getPixelForValue(binLabels[numBins - 1]);
            // Standard width of one category bar spacing
            const step = numBins > 1 ? (xLast - x0) / (numBins - 1) : 0;
            const xStart = x0 - step / 2;
            const xEnd = xLast + step / 2;

            const drawLine = (val, color, label, isDashed = true) => {
              if (val === null || val === undefined) return;
              const pct = (val - minVal) / range;
              const x = xStart + pct * (xEnd - xStart);

              drawCtx.save();
              drawCtx.beginPath();
              drawCtx.strokeStyle = color;
              drawCtx.lineWidth = 2;
              if (isDashed) {
                drawCtx.setLineDash([6, 3]);
              } else {
                drawCtx.setLineDash([]);
              }
              drawCtx.moveTo(x, top);
              drawCtx.lineTo(x, bottom);
              drawCtx.stroke();

              // Label
              drawCtx.fillStyle = color;
              drawCtx.font = 'bold 11px Inter, sans-serif';
              drawCtx.textAlign = 'center';
              drawCtx.fillText(`${label}: ${val.toFixed(4)}`, x, top - 8);
              drawCtx.restore();
            };

            if (info.lo != null) drawLine(info.lo, '#ef4444', t('col_lo'));
            if (info.up != null) drawLine(info.up, '#ef4444', t('col_up'));
            if (result) drawLine(result.mean, '#10b981', t('col_mean'), false);
          }
        }]
      });

    } else {
      // Scatter mode (Original)
      const pts = info.samples.map((s,i)=>({x:i+1, y:s.value}));
      const datasets = [{
        label: testName, data: pts, pointRadius: 5, pointHoverRadius: 8,
        backgroundColor: pts.map(p => {
          if (info.lo!=null && p.y<info.lo) return '#ef4444';
          if (info.up!=null && p.y>info.up) return '#ef4444';
          return '#60a5fa';
        }),
      }];
      if (info.lo != null) datasets.push({ label:t('col_lo'), data:pts.map(p=>({x:p.x,y:info.lo})), type:'line', borderColor:'#f87171', borderDash:[6,3], borderWidth:2, pointRadius:0, fill:false });
      if (info.up != null) datasets.push({ label:t('col_up'), data:pts.map(p=>({x:p.x,y:info.up})), type:'line', borderColor:'#f87171', borderDash:[6,3], borderWidth:2, pointRadius:0, fill:false });
      if (result) datasets.push({ label:t('col_mean'), data:pts.map(p=>({x:p.x,y:result.mean})), type:'line', borderColor:'#34d399', borderDash:[4,4], borderWidth:2, pointRadius:0, fill:false });

      chartInstance = new Chart(ctx, {
        type:'scatter', data:{ datasets },
        options:{
          responsive:true, maintainAspectRatio:false,
          plugins:{ legend:{ labels:{ color: tickColor }},
            tooltip:{ callbacks:{ label: tooltipCtx => { const s = info.samples[tooltipCtx.dataIndex]; return `#${tooltipCtx.dataIndex+1} ${s?.serial||''}: ${tooltipCtx.parsed.y.toFixed(4)}`; }}}
          },
          scales:{
            x:{ title:{display:true,text:t('sample_num'),color:tickColor}, grid:{color:gridColor}, ticks:{color:tickColor} },
            y:{ title:{display:true,text:`${t('col_value')} (${info.unit||''})`,color:tickColor}, grid:{color:gridColor}, ticks:{color:tickColor} }
          }
        }
      });
    }
  } catch (e) {
    console.error("Error in showWave:", e);
    alert("Error showing chart: " + e.message);
  }
}

function closeChart() {
  activeTestName = null;
  document.getElementById('chartSection').classList.add('hidden');
  if (chartInstance) { chartInstance.destroy(); chartInstance = null; }
  if (timeChartInstance) { timeChartInstance.destroy(); timeChartInstance = null; }
}
function exportChartPNG() {

  if (!chartInstance) {
    alert('No chart');
    return;
  }

  const link = document.createElement('a');

  link.download =
    `${activeTestName}_${activeChartMode}.png`;

  link.href =
    chartInstance.toBase64Image();

  link.click();
}
function exportChartData() {

  if (!activeTestName) {
    alert('No active chart');
    return;
  }

  const info = Object.values(allTestAgg)
    .find(x => x.displayName === activeTestName);

  if (!info) {
    alert('No data');
    return;
  }

  const wb = XLSX.utils.book_new();

  // Add sample data sheet
  const rows = [];
  info.samples.forEach((s, i) => {
    const date = parseSerialTime(s.serial, s.recordDate);
    rows.push({
      Index: i + 1,
      Serial: s.serial,
      Date: date ? date.toLocaleDateString('th-TH') : '',
      Time: date ? date.toLocaleTimeString('th-TH', { hour12: false }) : '',
      Value: s.value,
      Judge: s.judge
    });
  });

  const ws = XLSX.utils.json_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, 'Sample Data');

  XLSX.writeFile(wb, `${activeTestName}_Data.xlsx`);
}

// Consolidated initialization
document.addEventListener('DOMContentLoaded', () => {
  console.log('DOM ready, initializing handlers');
  initTheme();
  changeLanguage(currentLang);
  
  // Check if there's previously loaded data and navigate accordingly
  checkLoadedData();

  const dropZone = document.getElementById('dropZone');
  const fileInput = document.getElementById('fileInput');

  dropZone.addEventListener('click', () => fileInput.click());

  dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('dragover'); });
  dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));
  dropZone.addEventListener('drop', e => {
    e.preventDefault();
    dropZone.classList.remove('dragover');
    handleFiles(e.dataTransfer.files);
  });

  fileInput.addEventListener('change', e => {
    console.log('File input changed, files:', e.target.files);
    handleFiles(e.target.files);
  });
});

// ===== File handling =====
function handleFiles(files) {
  if (!files || files.length === 0) {
    console.warn('No files selected');
    return;
  }
  const filesArray = Array.from(files);
  const fileInputElem = document.getElementById('fileInput');
  if (fileInputElem) fileInputElem.value = '';

  let allRecords = [], loaded = 0;

  console.log('Starting to process', filesArray.length, 'files');
  filesArray.forEach(file => {
    console.log('Processing file', file.name);
    const reader = new FileReader();
    const isExcel = file.name.toLowerCase().endsWith('.xlsx') || file.name.toLowerCase().endsWith('.xls');

    reader.onload = (e) => {
      try {
        let csvText = '';
        if (isExcel) {
          if (typeof XLSX === 'undefined') {
            console.error('XLSX library not loaded');
            alert(t('xlsx_not_loaded'));
            return;
          }
          const data = new Uint8Array(e.target.result);
          const workbook = XLSX.read(data, { type: 'array' });
          csvText = XLSX.utils.sheet_to_csv(workbook.Sheets[workbook.SheetNames[0]]);
        } else {
          csvText = e.target.result;
        }
        allRecords = allRecords.concat(parseCSV(csvText));
        console.log('Parsed records from', file.name, '- total records so far:', allRecords.length);
      } catch (err) {
        console.error('Error parsing file', file.name, err);
        alert(t('read_error').replace('{fileName}', file.name) + err.message);
      }

      if (++loaded === filesArray.length) {
        console.log('All files loaded');
        if (allRecords.length === 0) {
          document.getElementById('uploadStatus').innerHTML = `<div style="text-align:center;color:#ef4444;font-weight:600;padding:20px">${t('upload_no_data')}</div>`;
          return;
        }
        globalRecords = allRecords;
        const agg = processRecords(allRecords);
        showSummary(allRecords, agg);
        showCpkTable(agg);
        
        const testerNames = allRecords.map(r => r['TesterName'] || r['Tester'] || r['Machine'] || '').filter(n => n);
        const uniqueTesterNames = [...new Set(testerNames)];
        const testerNameStr = uniqueTesterNames.length > 0 ? `TesterName: ${uniqueTesterNames.join(', ')}` : `✅ โหลดไฟล์สำเร็จ ${filesArray.length} ไฟล์ — วิเคราะห์ข้อมูลทั้งหมด ${allRecords.length} รายการ`;
        document.getElementById('uploadStatus').innerHTML = `<div style="text-align:center;color:#34d399;font-weight:600;padding:20px">${testerNameStr}</div>`;
        
        // Set tester name in summary page
        const summaryTesterName = document.getElementById('summaryTesterName');
        if (summaryTesterName && uniqueTesterNames.length > 0) {
          summaryTesterName.textContent = `TesterName: ${uniqueTesterNames.join(', ')}`;
        }
        
        // Navigate to summary page after successful load
        setTimeout(() => {
          goToSummary();
        }, 500);
      }
    };

    reader.onerror = (e) => {
      console.error('File read error for', file.name, e);
      alert(t('read_failed').replace('{fileName}', file.name));
      if (++loaded === filesArray.length) {
        if (allRecords.length === 0) {
          document.getElementById('uploadStatus').innerHTML = `<div style="text-align:center;color:#ef4444;font-weight:600;padding:20px">${t('upload_no_data')}</div>`;
        } else {
          globalRecords = allRecords;
          const agg = processRecords(allRecords);
          showSummary(allRecords, agg);
          showCpkTable(agg);
          
          const testerNames = allRecords.map(r => r['TesterName'] || r['Tester'] || r['Machine'] || '').filter(n => n);
          const uniqueTesterNames = [...new Set(testerNames)];
          const testerNameStr = uniqueTesterNames.length > 0 ? `TesterName: ${uniqueTesterNames.join(', ')}` : `✅ โหลดไฟล์สำเร็จ ${filesArray.length} ไฟล์ — วิเคราะห์ข้อมูลทั้งหมด ${allRecords.length} รายการ`;
          document.getElementById('uploadStatus').innerHTML = `<div style="text-align:center;color:#34d399;font-weight:600;padding:20px">${testerNameStr}</div>`;
          
          // Set tester name in summary page
          const summaryTesterName = document.getElementById('summaryTesterName');
          if (summaryTesterName && uniqueTesterNames.length > 0) {
            summaryTesterName.textContent = `TesterName: ${uniqueTesterNames.join(', ')}`;
          }
          
          // Navigate to summary page after successful load
          setTimeout(() => {
            goToSummary();
          }, 500);
        }
      }
    };

    if (isExcel) {
      console.log('Reading Excel file as array buffer');
      reader.readAsArrayBuffer(file);
    } else {
      console.log('Reading text file as text');
      reader.readAsText(file);
    }
  });
}

function exportAll() {
  console.log('exportAll called');
  const rows = [];
  for (const r of allCpkRows) {
    rows.push({
      [t('col_name')]: r.name,
      [t('col_step')]: r.step,
      'N': r.n,
      [t('col_mean')]: r.mean,
      [t('col_sd')]: r.sd,
      [t('col_lo')]: r.lo,
      [t('col_up')]: r.up,
      [t('col_unit')]: r.unit,
      'Cp': r.cp === Infinity ? '∞' : r.cp,
      'Cpk': r.cpk === Infinity ? '∞' : r.cpk,
    });
  }
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'CPK_All');
  const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'cpk_all_export.xlsx';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function exportFiltered() {
  const sortVal = document.getElementById('sortSelect')?.value || 'cpk-asc';
  const judgeVal = document.getElementById('judgeFilter')?.value || 'all';
  const search = document.getElementById('searchInput')?.value.toLowerCase() || '';

  const filteredRows = allCpkRows.filter(r => {
    if (search) {
      const searchText = JSON.stringify(r).toLowerCase();

  if (!searchText.includes(search)) return false;
}
    if (judgeVal === 'hasNG') {
      return allTestAgg[r.name]?.judges.some(j => j === 'NG');
    } else if (judgeVal === 'allOK') {
      return !allTestAgg[r.name]?.judges.some(j => j === 'NG');
    }
    return true;
  });

  filteredRows.sort((a, b) => {
    if (sortVal === 'cpk-asc') {
      return (a.cpk === Infinity ? 9999 : a.cpk) - (b.cpk === Infinity ? 9999 : b.cpk);
    } else if (sortVal === 'cpk-desc') {
      return (b.cpk === Infinity ? 9999 : b.cpk) - (a.cpk === Infinity ? 9999 : a.cpk);
    } else if (sortVal === 'name-asc') {
      return a.name.localeCompare(b.name);
    } else if (sortVal === 'name-desc') {
      return b.name.localeCompare(a.name);
    } else if (sortVal === 'n-desc') {
      return b.n - a.n;
    } else if (sortVal === 'n-asc') {
      return a.n - b.n;
    } else if (sortVal === 'mean-asc') {
      return a.mean - b.mean;
    } else if (sortVal === 'mean-desc') {
      return b.mean - a.mean;
    }
    return 0;
  });

  const rows = [];
  for (const r of filteredRows) {
    const st = getStatus(r.cpk);
    rows.push({
      [t('col_name')]: r.name,
      [t('col_step')]: r.step,
      'N': r.n,
      [t('col_mean')]: r.mean,
      [t('col_sd')]: r.sd,
      [t('col_lo')]: r.lo,
      [t('col_up')]: r.up,
      [t('col_unit')]: r.unit,
      'Cp': r.cp === Infinity ? '∞' : r.cp,
      'Cpk': r.cpk === Infinity ? '∞' : r.cpk,
      [t('col_status')]: st
    });
  }
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'CPK_Data');
  XLSX.writeFile(wb, 'cpk_export.xlsx');
}

// Duplicate code removed – previous stray file handling loop eliminated
