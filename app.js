/* ==========================================================================
   Chomthong Hospital Antibiotics Dashboard - Logic & Application Code
   ========================================================================== */

// Global State
let rawRecords = [];
let filteredRecords = [];
let currentSortColumn = 'labDate';
let currentSortDir = 'desc';
let currentPage = 1;
let itemsPerPage = 25;
let lastUpdated = new Date();
let currentTheme = localStorage.getItem('chomthong_theme') || 'dark';

// Chart Instances
let trendChartInstance = null;
let drugShareChartInstance = null;
let reasonChartInstance = null;
let wardChartInstance = null;
let escalateTargetChartInstance = null;

// Primary Google Sheets CSV Endpoint
const GOOGLE_SHEET_CSV_URL = 'https://docs.google.com/spreadsheets/d/1-RfQMF4IJmnXrZGv4qRnX9ebEV9NzHdeBtJZK-UFlqk/export?format=csv&gid=1406102493';
const GOOGLE_SHEET_GVIZ_URL = 'https://docs.google.com/spreadsheets/d/1-RfQMF4IJmnXrZGv4qRnX9ebEV9NzHdeBtJZK-UFlqk/gviz/tq?tqx=out:csv&gid=1406102493';

// Initialize App
document.addEventListener('DOMContentLoaded', () => {
  initTheme();
  lucide.createIcons();
  initEventListeners();
  loadInitialData();
});

// Theme Management
function initTheme() {
  applyTheme(currentTheme);
}

function applyTheme(theme) {
  currentTheme = theme;
  document.documentElement.setAttribute('data-theme', theme);
  localStorage.setItem('chomthong_theme', theme);

  const themeIcon = document.getElementById('themeIcon');
  const themeText = document.getElementById('themeText');

  if (theme === 'light') {
    if (themeIcon) themeIcon.setAttribute('data-lucide', 'moon');
    if (themeText) themeText.textContent = 'ธีมมืด';
  } else {
    if (themeIcon) themeIcon.setAttribute('data-lucide', 'sun');
    if (themeText) themeText.textContent = 'ธีมสว่าง';
  }

  lucide.createIcons();

  // Update chart text & grid colors if charts are already initialized
  if (filteredRecords.length > 0) {
    updateCharts();
  }
}

// Load Initial Data (Always fetch latest live data from Google Sheets; fall back to data.js only on error)
function loadInitialData() {
  fetchLiveData(true);
}

// Fetch Live Data from Google Sheets
async function fetchLiveData(isInitialLoad = false) {
  const refreshBtn = document.getElementById('refreshBtn');
  const refreshIcon = refreshBtn ? refreshBtn.querySelector('.icon-refresh') : null;
  
  if (refreshBtn) refreshBtn.disabled = true;
  if (refreshIcon) refreshIcon.classList.add('icon-spin');
  
  updateSyncStatus('loading', 'กำลังโหลดข้อมูลล่าสุด...');

  try {
    // Attempt fetch from primary export URL with cache-busting
    const cacheBuster = `&_t=${Date.now()}`;
    let response = await fetch(GOOGLE_SHEET_CSV_URL + cacheBuster).catch(() => null);

    if (!response || !response.ok) {
      // Fallback to gviz endpoint if primary fetch failed
      response = await fetch(GOOGLE_SHEET_GVIZ_URL + cacheBuster).catch(() => null);
    }

    if (response && response.ok) {
      const csvText = await response.text();
      if (!csvText || !csvText.includes('ประทับเวลา')) {
        throw new Error('ข้อมูลที่ได้รับจาก Google Sheets ไม่ถูกต้อง');
      }
      parseAndSetData(csvText, 'online');
      updateLastUpdatedTime(new Date());
      updateSyncStatus('online', 'เชื่อมต่อ Google Sheets สด');
      if (!isInitialLoad) {
        showToast('อัปเดตข้อมูลสดจาก Google Sheets เรียบร้อยแล้ว!', 'success');
      }
    } else {
      throw new Error('ไม่สามารถดึงข้อมูลจาก Google Sheets ได้');
    }
  } catch (err) {
    console.warn('Network fetch error, retaining/falling back to offline data:', err);
    if (rawRecords.length === 0 && typeof INITIAL_CSV !== 'undefined' && INITIAL_CSV.trim().length > 0) {
      parseAndSetData(INITIAL_CSV, 'offline');
      updateLastUpdatedTime(new Date());
    }
    updateSyncStatus('offline', 'โหมดออฟไลน์ / สำรอง');
    showToast('ใช้ออฟไลน์สำรอง (เกิดข้อผิดพลาดในการดึงข้อมูลสด)', 'info');
  } finally {
    if (refreshBtn) refreshBtn.disabled = false;
    if (refreshIcon) refreshIcon.classList.remove('icon-spin');
  }
}

// Parse CSV text and normalize records
function parseAndSetData(csvText, mode) {
  Papa.parse(csvText, {
    header: false,
    skipEmptyLines: true,
    complete: (results) => {
      const rows = results.data;
      if (!rows || rows.length < 2) return;

      // Header row is at index 0 (or find row with 'ประทับเวลา')
      let startIdx = 0;
      for (let i = 0; i < Math.min(10, rows.length); i++) {
        if (rows[i][0] && rows[i][0].includes('ประทับเวลา')) {
          startIdx = i + 1;
          break;
        }
      }

      const records = [];
      for (let i = startIdx; i < rows.length; i++) {
        const row = rows[i];
        if (row.length < 5) continue;

        const timestampStr = row[0] ? row[0].trim() : '';
        const orderId = row[1] ? row[1].trim() : '';
        const hn = row[2] ? row[2].trim() : '';
        const labDateStr = row[3] ? row[3].trim() : '';
        const ward = row[4] ? row[4].trim() : 'Unspecified';
        const drug = row[5] ? row[5].trim() : 'Unspecified';
        const reason = row[6] ? row[6].trim() : 'Unspecified';
        const escalateDrug = row[7] ? row[7].trim() : '';

        // Normalize Dates
        const labParsed = parseFlexibleDate(labDateStr);
        const timeParsed = parseFlexibleDate(timestampStr);

        records.push({
          rawId: i,
          id: orderId,
          hn: hn,
          labDateStr: labDateStr,
          labDate: labParsed.date,
          labDateFormatted: labParsed.formatted,
          timestampStr: timestampStr,
          timestamp: timeParsed.date,
          ward: normalizeWard(ward),
          drug: normalizeDrug(drug),
          reason: reason,
          reasonCategory: classifyReasonCategory(reason),
          escalateDrug: escalateDrug
        });
      }

      rawRecords = records;
      populateFilterDropdowns();
      applyFilters();
    }
  });
}

/* Date Parser Function */
function parseFlexibleDate(str) {
  if (!str) return { date: new Date(0), formatted: '-' };
  
  // Clean string
  let cleaned = str.split(',')[0].trim(); // take date part if timestamp
  const parts = cleaned.split('/');

  if (parts.length === 3) {
    let day = parseInt(parts[0], 10);
    let month = parseInt(parts[1], 10) - 1; // 0-indexed month
    let year = parseInt(parts[2], 10);

    // Normalize BE year or typos
    if (year >= 2500) {
      year = year - 543;
    } else if (year >= 60 && year <= 99) {
      // Typo handling e.g. 0067 -> 2024 or 2567
      year = 2000 + (year % 100);
    } else if (year < 100) {
      year = 2000 + year;
    }

    const d = new Date(year, month, day);
    if (!isNaN(d.getTime())) {
      const pad = (n) => String(n).padStart(2, '0');
      const formatted = `${pad(day)}/${pad(month + 1)}/${year}`;
      return { date: d, formatted: formatted };
    }
  }

  // Fallback direct parse
  const fallback = new Date(str);
  if (!isNaN(fallback.getTime())) {
    const pad = (n) => String(n).padStart(2, '0');
    const formatted = `${pad(fallback.getDate())}/${pad(fallback.getMonth() + 1)}/${fallback.getFullYear()}`;
    return { date: fallback, formatted: formatted };
  }

  return { date: new Date(0), formatted: str };
}

// Normalization Helpers
function normalizeWard(ward) {
  if (!ward) return 'Unspecified';
  let w = ward.toUpperCase().trim();
  if (w.includes('MICU')) return 'MICU';
  if (w.includes('SICU')) return 'SICU';
  if (w.includes('NICU')) return 'NICU';
  if (w.includes('PICU')) return 'PICU';
  return w;
}

function normalizeDrug(drug) {
  if (!drug) return 'Unspecified';
  let d = drug.trim();
  const lower = d.toLowerCase();
  if (lower.includes('meropenem')) return 'Meropenem';
  if (lower.includes('tazocin') || lower.includes('piperacillin')) return 'Tazocin';
  if (lower.includes('colistin')) return 'Colistin';
  if (lower.includes('vancomycin')) return 'Vancomycin';
  if (lower.includes('sulperazole')) return 'Sulperazole';
  return d;
}

function classifyReasonCategory(reason) {
  if (!reason) return 'อื่นๆ';
  if (reason.includes('(1)') || reason.toLowerCase().includes('de-escalate')) {
    return '(1) De-escalate';
  }
  if (reason.includes('(6)') || reason.toLowerCase().includes('escalate')) {
    return '(6) Escalate (เปลี่ยนยาใหม่)';
  }
  if (reason.includes('(4)') || reason.toLowerCase().includes('clinical improve')) {
    return '(4) Clinical improve';
  }
  if (reason.includes('(2)')) {
    return '(2) รักษาด้วยยาเดิมตามผลเพาะเชื้อ';
  }
  if (reason.includes('(3)')) {
    return '(3) ใช้ยาเดิมระหว่างรอผลเพาะเชื้อ';
  }
  if (reason.includes('(5)')) {
    return '(5) เหตุผลอื่น ๆ';
  }
  return 'อื่นๆ';
}

// Populate Filter Dropdowns
function populateFilterDropdowns() {
  const wardSelect = document.getElementById('wardFilter');
  const drugSelect = document.getElementById('drugFilter');
  const reasonSelect = document.getElementById('reasonFilter');

  const wards = new Set();
  const drugs = new Set();
  const categories = new Set();

  rawRecords.forEach(r => {
    if (r.ward) wards.add(r.ward);
    if (r.drug) drugs.add(r.drug);
    if (r.reasonCategory) categories.add(r.reasonCategory);
  });

  // Preserve selections
  const selectedWard = wardSelect.value;
  const selectedDrug = drugSelect.value;
  const selectedReason = reasonSelect.value;

  // Build Options
  wardSelect.innerHTML = '<option value="ALL">ทั้งหมดทุกวอร์ด</option>' + 
    Array.from(wards).sort().map(w => `<option value="${w}">${w}</option>`).join('');
  
  drugSelect.innerHTML = '<option value="ALL">ทั้งหมดทุกยา</option>' + 
    Array.from(drugs).sort().map(d => `<option value="${d}">${d}</option>`).join('');

  reasonSelect.innerHTML = '<option value="ALL">ทั้งหมดทุกกลุ่มเหตุผล</option>' + 
    Array.from(categories).sort().map(c => `<option value="${c}">${c}</option>`).join('');

  wardSelect.value = wards.has(selectedWard) ? selectedWard : 'ALL';
  drugSelect.value = drugs.has(selectedDrug) ? selectedDrug : 'ALL';
  reasonSelect.value = categories.has(selectedReason) ? selectedReason : 'ALL';
}

// Filter Engine
function applyFilters() {
  const startDateVal = document.getElementById('startDate').value;
  const endDateVal = document.getElementById('endDate').value;
  const dateTarget = document.getElementById('dateTarget').value;
  const wardVal = document.getElementById('wardFilter').value;
  const drugVal = document.getElementById('drugFilter').value;
  const reasonVal = document.getElementById('reasonFilter').value;
  const hnSearchVal = document.getElementById('hnSearch').value.trim().toLowerCase();

  const startObj = startDateVal ? new Date(startDateVal) : null;
  const endObj = endDateVal ? new Date(endDateVal + 'T23:59:59') : null;

  filteredRecords = rawRecords.filter(r => {
    // Date filter
    const targetDate = dateTarget === 'timestamp' ? r.timestamp : r.labDate;
    if (startObj && targetDate < startObj) return false;
    if (endObj && targetDate > endObj) return false;

    // Ward filter
    if (wardVal !== 'ALL' && r.ward !== wardVal) return false;

    // Drug filter
    if (drugVal !== 'ALL' && r.drug !== drugVal) return false;

    // Reason filter
    if (reasonVal !== 'ALL' && r.reasonCategory !== reasonVal) return false;

    // HN Search filter
    if (hnSearchVal.length > 0) {
      const hnMatch = r.hn.toLowerCase().includes(hnSearchVal);
      const idMatch = r.id.toLowerCase().includes(hnSearchVal);
      if (!hnMatch && !idMatch) return false;
    }

    return true;
  });

  currentPage = 1;
  updateDashboardViews();
}

// Update All Views (KPIs, Charts, Table)
function updateDashboardViews() {
  updateKPIs();
  updateCharts();
  updateTable();
}

/* KPI Calculations */
function updateKPIs() {
  const totalOrders = filteredRecords.length;
  const uniqueHNs = new Set(filteredRecords.map(r => r.hn).filter(Boolean)).size;

  let deescalateCount = 0;
  let escalateCount = 0;

  const drugCounts = {};
  const wardCounts = {};

  filteredRecords.forEach(r => {
    if (r.reasonCategory.includes('(1)')) deescalateCount++;
    if (r.reasonCategory.includes('(6)')) escalateCount++;

    if (r.drug) drugCounts[r.drug] = (drugCounts[r.drug] || 0) + 1;
    if (r.ward) wardCounts[r.ward] = (wardCounts[r.ward] || 0) + 1;
  });

  const deescalateRate = totalOrders > 0 ? ((deescalateCount / totalOrders) * 100).toFixed(1) : '0';
  const escalateRate = totalOrders > 0 ? ((escalateCount / totalOrders) * 100).toFixed(1) : '0';

  // Top Drug
  let topDrug = '-';
  let topDrugCount = 0;
  Object.entries(drugCounts).forEach(([drug, count]) => {
    if (count > topDrugCount) {
      topDrugCount = count;
      topDrug = drug;
    }
  });
  const topDrugShare = totalOrders > 0 ? ((topDrugCount / totalOrders) * 100).toFixed(1) : '0';

  // Top Ward
  let topWard = '-';
  let topWardCount = 0;
  Object.entries(wardCounts).forEach(([ward, count]) => {
    if (count > topWardCount) {
      topWardCount = count;
      topWard = ward;
    }
  });
  const topWardShare = totalOrders > 0 ? ((topWardCount / totalOrders) * 100).toFixed(1) : '0';

  // Update DOM Elements
  document.getElementById('kpiTotalOrders').textContent = totalOrders.toLocaleString();
  document.getElementById('kpiUniquePatients').textContent = uniqueHNs.toLocaleString();
  
  document.getElementById('kpiDeescalateRate').textContent = `${deescalateRate}%`;
  document.getElementById('kpiDeescalateCount').textContent = deescalateCount.toLocaleString();

  document.getElementById('kpiEscalateRate').textContent = `${escalateRate}%`;
  document.getElementById('kpiEscalateCount').textContent = escalateCount.toLocaleString();

  document.getElementById('kpiTopDrug').textContent = topDrug;
  document.getElementById('kpiTopDrugShare').textContent = `${topDrugShare}%`;

  document.getElementById('kpiTopWard').textContent = topWard;
  document.getElementById('kpiTopWardShare').textContent = `${topWardShare}%`;
}

function getChartThemeColors() {
  const isLight = currentTheme === 'light';
  return {
    textColor: isLight ? '#1e293b' : '#f8fafc',
    subTextColor: isLight ? '#475569' : '#94a3b8',
    gridColor: isLight ? 'rgba(0, 0, 0, 0.07)' : 'rgba(255, 255, 255, 0.05)',
    tooltipBg: isLight ? '#ffffff' : '#1e293b',
    tooltipTitle: isLight ? '#0f172a' : '#f8fafc',
    borderColor: isLight ? '#ffffff' : '#0b1329'
  };
}

/* Charts Updates */
function updateCharts() {
  renderTrendChart();
  renderDrugShareChart();
  renderReasonChart();
  renderWardChart();
  renderEscalateTargetChart();
}

// 1. Trend Chart (Monthly Orders)
function renderTrendChart() {
  const ctx = document.getElementById('trendChart').getContext('2d');
  const colors = getChartThemeColors();
  
  // Aggregate monthly
  const monthlyData = {};
  filteredRecords.forEach(r => {
    if (r.labDate && !isNaN(r.labDate.getTime()) && r.labDate.getFullYear() > 2000) {
      const key = `${r.labDate.getFullYear()}-${String(r.labDate.getMonth() + 1).padStart(2, '0')}`;
      monthlyData[key] = (monthlyData[key] || 0) + 1;
    }
  });

  const sortedKeys = Object.keys(monthlyData).sort();
  const labels = sortedKeys.map(k => {
    const [y, m] = k.split('-');
    const thaiMonths = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
    return `${thaiMonths[parseInt(m, 10) - 1]} ${parseInt(y, 10) + 543}`;
  });
  const data = sortedKeys.map(k => monthlyData[k]);

  if (trendChartInstance) trendChartInstance.destroy();

  trendChartInstance = new Chart(ctx, {
    type: 'line',
    data: {
      labels: labels,
      datasets: [{
        label: 'จำนวนการสั่งใช้ยา (รายการ)',
        data: data,
        borderColor: '#3b82f6',
        backgroundColor: 'rgba(59, 130, 246, 0.15)',
        fill: true,
        tension: 0.35,
        pointBackgroundColor: '#2563eb',
        pointRadius: 4,
        pointHoverRadius: 6
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { display: false },
        tooltip: {
          mode: 'index',
          intersect: false,
          backgroundColor: colors.tooltipBg,
          titleColor: colors.tooltipTitle,
          bodyColor: '#2563eb',
          borderColor: 'rgba(0,0,0,0.1)',
          borderWidth: 1
        }
      },
      scales: {
        x: {
          grid: { color: colors.gridColor },
          ticks: { color: colors.subTextColor, font: { family: 'Prompt' } }
        },
        y: {
          beginAtZero: true,
          grid: { color: colors.gridColor },
          ticks: { color: colors.subTextColor, font: { family: 'Prompt' } }
        }
      }
    }
  });
}

// 2. Drug Share Doughnut Chart
function renderDrugShareChart() {
  const ctx = document.getElementById('drugShareChart').getContext('2d');
  const themeColors = getChartThemeColors();
  
  const drugCounts = {};
  filteredRecords.forEach(r => {
    if (r.drug) drugCounts[r.drug] = (drugCounts[r.drug] || 0) + 1;
  });

  const labels = Object.keys(drugCounts);
  const data = Object.values(drugCounts);

  const colors = ['#3b82f6', '#14b8a6', '#f59e0b', '#a855f7', '#f43f5e', '#6366f1', '#10b981'];

  if (drugShareChartInstance) drugShareChartInstance.destroy();

  drugShareChartInstance = new Chart(ctx, {
    type: 'doughnut',
    data: {
      labels: labels,
      datasets: [{
        data: data,
        backgroundColor: colors.slice(0, labels.length),
        borderColor: themeColors.borderColor,
        borderWidth: 2
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          position: 'right',
          labels: { color: themeColors.textColor, font: { family: 'Prompt', size: 12 } }
        }
      },
      cutout: '65%'
    }
  });
}

// 3. Reason Bar Chart
function renderReasonChart() {
  const ctx = document.getElementById('reasonChart').getContext('2d');
  const colors = getChartThemeColors();

  const reasonCounts = {};
  filteredRecords.forEach(r => {
    const cat = r.reasonCategory || 'อื่นๆ';
    reasonCounts[cat] = (reasonCounts[cat] || 0) + 1;
  });

  const labels = Object.keys(reasonCounts);
  const data = Object.values(reasonCounts);

  if (reasonChartInstance) reasonChartInstance.destroy();

  reasonChartInstance = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: labels,
      datasets: [{
        label: 'จำนวนรายการ',
        data: data,
        backgroundColor: [
          '#10b981', // De-escalate (Green)
          '#3b82f6', // Keep original (Blue)
          '#a855f7', // Waiting culture (Purple)
          '#14b8a6', // Clinical improve (Teal)
          '#64748b', // Other (Slate)
          '#f59e0b'  // Escalate (Amber)
        ],
        borderRadius: 6
      }]
    },
    options: {
      indexAxis: 'y',
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { display: false }
      },
      scales: {
        x: {
          beginAtZero: true,
          grid: { color: colors.gridColor },
          ticks: { color: colors.subTextColor }
        },
        y: {
          grid: { display: false },
          ticks: { color: colors.textColor, font: { family: 'Prompt', size: 11 } }
        }
      }
    }
  });
}

// 4. Ward Bar Chart
function renderWardChart() {
  const ctx = document.getElementById('wardChart').getContext('2d');
  const colors = getChartThemeColors();

  const wardCounts = {};
  filteredRecords.forEach(r => {
    if (r.ward) wardCounts[r.ward] = (wardCounts[r.ward] || 0) + 1;
  });

  const sortedWards = Object.entries(wardCounts).sort((a, b) => b[1] - a[1]);
  const labels = sortedWards.map(item => item[0]);
  const data = sortedWards.map(item => item[1]);

  if (wardChartInstance) wardChartInstance.destroy();

  wardChartInstance = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: labels,
      datasets: [{
        label: 'รายการสั่งใช้ยา',
        data: data,
        backgroundColor: 'rgba(99, 102, 241, 0.75)',
        borderColor: '#818cf8',
        borderWidth: 1,
        borderRadius: 6
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { display: false }
      },
      scales: {
        x: {
          grid: { display: false },
          ticks: { color: colors.textColor, font: { family: 'Prompt' } }
        },
        y: {
          beginAtZero: true,
          grid: { color: colors.gridColor },
          ticks: { color: colors.subTextColor }
        }
      }
    }
  });
}

// 5. Escalated Target Drugs Chart
function renderEscalateTargetChart() {
  const ctx = document.getElementById('escalateTargetChart').getContext('2d');
  const colors = getChartThemeColors();

  const targetCounts = {};
  filteredRecords.forEach(r => {
    if (r.reasonCategory.includes('(6)') && r.escalateDrug) {
      let drugName = r.escalateDrug.trim();
      if (drugName) {
        targetCounts[drugName] = (targetCounts[drugName] || 0) + 1;
      }
    }
  });

  const sortedTargets = Object.entries(targetCounts).sort((a, b) => b[1] - a[1]).slice(0, 10);
  const labels = sortedTargets.map(item => item[0]);
  const data = sortedTargets.map(item => item[1]);

  if (escalateTargetChartInstance) escalateTargetChartInstance.destroy();

  escalateTargetChartInstance = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: labels.length > 0 ? labels : ['ไม่มีข้อมูลการ Escalate ในช่วงนี้'],
      datasets: [{
        label: 'จำนวนครั้งที่เลือกใช้',
        data: data.length > 0 ? data : [0],
        backgroundColor: 'rgba(245, 158, 11, 0.75)',
        borderColor: '#fbbf24',
        borderWidth: 1,
        borderRadius: 6
      }]
    },
    options: {
      indexAxis: 'y',
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { display: false }
      },
      scales: {
        x: {
          beginAtZero: true,
          grid: { color: colors.gridColor },
          ticks: { color: colors.subTextColor, stepSize: 1 }
        },
        y: {
          grid: { display: false },
          ticks: { color: colors.textColor, font: { family: 'Prompt' } }
        }
      }
    }
  });
}

/* Table Render & Logic */
function updateTable() {
  const tableBody = document.getElementById('tableBody');
  const tableMatchCount = document.getElementById('tableMatchCount');

  tableMatchCount.textContent = `${filteredRecords.length.toLocaleString()} รายการ`;

  // Sort
  const sorted = [...filteredRecords].sort((a, b) => {
    let valA = a[currentSortColumn];
    let valB = b[currentSortColumn];

    if (valA instanceof Date) valA = valA.getTime();
    if (valB instanceof Date) valB = valB.getTime();

    if (valA < valB) return currentSortDir === 'asc' ? -1 : 1;
    if (valA > valB) return currentSortDir === 'asc' ? 1 : -1;
    return 0;
  });

  // Pagination
  const totalItems = sorted.length;
  const totalPages = Math.ceil(totalItems / itemsPerPage) || 1;
  if (currentPage > totalPages) currentPage = totalPages;

  const startIdx = (currentPage - 1) * itemsPerPage;
  const pageRecords = sorted.slice(startIdx, startIdx + itemsPerPage);

  // Render Rows
  if (pageRecords.length === 0) {
    tableBody.innerHTML = `
      <tr>
        <td colspan="9" style="text-align: center; padding: 2rem; color: var(--text-muted);">
          ไม่พบข้อมูลที่ตรงกับเงื่อนไขตัวกรอง
        </td>
      </tr>
    `;
  } else {
    tableBody.innerHTML = pageRecords.map((r, idx) => `
      <tr>
        <td>${startIdx + idx + 1}</td>
        <td><strong>${r.id || '-'}</strong></td>
        <td><code class="text-blue">${r.hn || '-'}</code></td>
        <td>${r.labDateFormatted}</td>
        <td><span class="badge badge-secondary">${r.ward}</span></td>
        <td><strong>${r.drug}</strong></td>
        <td>${getReasonBadge(r.reasonCategory, r.reason)}</td>
        <td>${r.escalateDrug ? `<span class="badge badge-warning">${r.escalateDrug}</span>` : '-'}</td>
        <td style="font-size:0.8rem; color:var(--text-muted);">${r.timestampStr || '-'}</td>
      </tr>
    `).join('');
  }

  renderPagination(totalItems, totalPages);
}

function getReasonBadge(category, fullReason) {
  if (category.includes('(1)')) {
    return `<span class="badge badge-success"><i data-lucide="arrow-down-right" class="icon-sm"></i> ${category}</span>`;
  }
  if (category.includes('(6)')) {
    return `<span class="badge badge-warning"><i data-lucide="arrow-up-right" class="icon-sm"></i> ${category}</span>`;
  }
  if (category.includes('(4)')) {
    return `<span class="badge badge-info"><i data-lucide="check" class="icon-sm"></i> ${category}</span>`;
  }
  return `<span class="badge badge-secondary">${category}</span>`;
}

function renderPagination(totalItems, totalPages) {
  const paginationInfo = document.getElementById('paginationInfo');
  const paginationControls = document.getElementById('paginationControls');

  const startIdx = totalItems > 0 ? (currentPage - 1) * itemsPerPage + 1 : 0;
  const endIdx = Math.min(currentPage * itemsPerPage, totalItems);

  paginationInfo.textContent = `แสดง ${startIdx.toLocaleString()} ถึง ${endIdx.toLocaleString()} จาก ${totalItems.toLocaleString()} รายการ`;

  let btnsHtml = `
    <button class="page-btn" ${currentPage === 1 ? 'disabled' : ''} onclick="changePage(1)">«</button>
    <button class="page-btn" ${currentPage === 1 ? 'disabled' : ''} onclick="changePage(${currentPage - 1})">‹</button>
  `;

  const maxVisiblePages = 5;
  let startPage = Math.max(1, currentPage - Math.floor(maxVisiblePages / 2));
  let endPage = Math.min(totalPages, startPage + maxVisiblePages - 1);

  if (endPage - startPage + 1 < maxVisiblePages) {
    startPage = Math.max(1, endPage - maxVisiblePages + 1);
  }

  for (let p = startPage; p <= endPage; p++) {
    btnsHtml += `
      <button class="page-btn ${p === currentPage ? 'active' : ''}" onclick="changePage(${p})">${p}</button>
    `;
  }

  btnsHtml += `
    <button class="page-btn" ${currentPage === totalPages ? 'disabled' : ''} onclick="changePage(${currentPage + 1})">›</button>
    <button class="page-btn" ${currentPage === totalPages ? 'disabled' : ''} onclick="changePage(${totalPages})">»</button>
  `;

  paginationControls.innerHTML = btnsHtml;
  lucide.createIcons();
}

window.changePage = function(page) {
  currentPage = page;
  updateTable();
};

/* Event Listeners Setup */
function initEventListeners() {
  // Theme Toggle Button
  const themeToggleBtn = document.getElementById('themeToggleBtn');
  if (themeToggleBtn) {
    themeToggleBtn.addEventListener('click', () => {
      const nextTheme = currentTheme === 'dark' ? 'light' : 'dark';
      applyTheme(nextTheme);
      showToast(`เปลี่ยนเป็น${nextTheme === 'light' ? 'ธีมสว่าง' : 'ธีมมืด'}แล้ว`, 'info');
    });
  }

  // Refresh Button
  document.getElementById('refreshBtn').addEventListener('click', () => {
    fetchLiveData();
  });

  // Reset Filters Button
  document.getElementById('resetFiltersBtn').addEventListener('click', () => {
    document.getElementById('startDate').value = '';
    document.getElementById('endDate').value = '';
    document.getElementById('dateTarget').value = 'labDate';
    document.getElementById('wardFilter').value = 'ALL';
    document.getElementById('drugFilter').value = 'ALL';
    document.getElementById('reasonFilter').value = 'ALL';
    document.getElementById('hnSearch').value = '';

    // Active preset to all
    document.querySelectorAll('.preset-btn').forEach(btn => btn.classList.remove('active'));
    document.querySelector('.preset-btn[data-preset="all"]').classList.add('active');

    applyFilters();
    showToast('รีเซ็ตตัวกรองทั้งหมดแล้ว', 'info');
  });

  // Quick Presets
  document.querySelectorAll('.preset-btn').forEach(btn => {
    btn.addEventListener('click', (e) => {
      document.querySelectorAll('.preset-btn').forEach(b => b.classList.remove('active'));
      e.target.classList.add('active');

      const preset = e.target.dataset.preset;
      applyPresetDate(preset);
    });
  });

  // Filter change listeners
  ['startDate', 'endDate', 'dateTarget', 'wardFilter', 'drugFilter', 'reasonFilter'].forEach(id => {
    document.getElementById(id).addEventListener('change', () => {
      applyFilters();
    });
  });

  // HN Search debounce
  let searchTimeout;
  document.getElementById('hnSearch').addEventListener('input', () => {
    clearTimeout(searchTimeout);
    searchTimeout = setTimeout(() => {
      applyFilters();
    }, 250);
  });

  // Per page select
  document.getElementById('perPageSelect').addEventListener('change', (e) => {
    itemsPerPage = parseInt(e.target.value, 10);
    currentPage = 1;
    updateTable();
  });

  // Sortable headers
  document.querySelectorAll('.sortable').forEach(th => {
    th.addEventListener('click', () => {
      const col = th.dataset.sort;
      if (currentSortColumn === col) {
        currentSortDir = currentSortDir === 'asc' ? 'desc' : 'asc';
      } else {
        currentSortColumn = col;
        currentSortDir = 'desc';
      }
      updateTable();
    });
  });

  // Export CSV
  document.getElementById('exportCsvBtn').addEventListener('click', () => {
    exportToCsv();
  });
}

// Preset Dates Handler
function applyPresetDate(preset) {
  const startDateInput = document.getElementById('startDate');
  const endDateInput = document.getElementById('endDate');

  const now = new Date();
  const pad = (n) => String(n).padStart(2, '0');

  if (preset === 'all') {
    startDateInput.value = '';
    endDateInput.value = '';
  } else if (preset === 'this-month') {
    const start = new Date(now.getFullYear(), now.getMonth(), 1);
    startDateInput.value = `${start.getFullYear()}-${pad(start.getMonth() + 1)}-01`;
    endDateInput.value = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
  } else if (preset === 'last-3-months') {
    const start = new Date(now.getFullYear(), now.getMonth() - 3, 1);
    startDateInput.value = `${start.getFullYear()}-${pad(start.getMonth() + 1)}-01`;
    endDateInput.value = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
  } else if (preset.startsWith('y')) {
    const year = preset.replace('y', '');
    startDateInput.value = `${year}-01-01`;
    endDateInput.value = `${year}-12-31`;
  }

  applyFilters();
}

// Export Filtered Records to CSV
function exportToCsv() {
  if (!filteredRecords || filteredRecords.length === 0) {
    showToast('ไม่มีข้อมูลสำหรับ Export', 'error');
    return;
  }

  const exportData = filteredRecords.map(r => ({
    'เลขที่ใบ': r.id,
    'HN': r.hn,
    'วันที่สั่งแลป': r.labDateFormatted,
    'Ward': r.ward,
    'ยาที่ใช้อยู่': r.drug,
    'การตัดสินใจ/ผลเพาะเชื้อ': r.reason,
    'ยาใหม่กรณี Escalate': r.escalateDrug,
    'ประทับเวลา': r.timestampStr
  }));

  const csv = Papa.unparse(exportData);
  const blob = new Blob(['\ufeff' + csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  
  const link = document.createElement('a');
  link.setAttribute('href', url);
  link.setAttribute('download', `Chomthong_Antibiotics_Usage_${new Date().toISOString().slice(0, 10)}.csv`);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);

  showToast('ดาวน์โหลด CSV สำเร็จ!', 'success');
}

// Helper: Status & Toast
function updateSyncStatus(type, message) {
  const statusText = document.getElementById('statusText');
  const syncStatus = document.getElementById('syncStatus');

  if (statusText) statusText.textContent = message;
  
  if (syncStatus) {
    const dot = syncStatus.querySelector('.status-dot');
    if (dot) {
      dot.className = `status-dot ${type}`;
    }
  }
}

function updateLastUpdatedTime(d) {
  const elem = document.getElementById('lastUpdatedTime');
  if (elem) {
    const pad = (n) => String(n).padStart(2, '0');
    elem.textContent = `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())} (${d.getDate()}/${d.getMonth() + 1}/${d.getFullYear()})`;
  }
}

function showToast(message, type = 'info') {
  const container = document.getElementById('toastContainer');
  if (!container) return;

  const toast = document.createElement('div');
  toast.className = `toast toast-${type}`;
  toast.innerHTML = `
    <i data-lucide="${type === 'success' ? 'check-circle' : type === 'error' ? 'alert-triangle' : 'info'}" class="icon-md"></i>
    <span>${message}</span>
  `;

  container.appendChild(toast);
  lucide.createIcons();

  setTimeout(() => {
    toast.style.opacity = '0';
    toast.style.transform = 'translateX(100%)';
    toast.style.transition = 'all 0.3s ease';
    setTimeout(() => toast.remove(), 300);
  }, 4000);
}
