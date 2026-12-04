// ==========================================================================
// 동적 데이터 저장소 (data.xlsx 연동 - 다중 연도 비교 지원)
// ==========================================================================
const ALL_PROJECTS = [];   // 모든 연도의 사업 행
let AVAILABLE_YEARS = [];  // 예: [2026, 2027]
let CURR_YEAR = 2027;      // 최신 연도 (당해연도)
let PREV_YEAR = 2026;      // 직전 연도
let GLOBAL_MODE = 'compare'; // 'compare' 또는 연도 문자열 ('2027', '2026' 등)
let CURRENT_VIEW = 'dashboard';
let ACTIVE_PROJECT_KEY = null;
let DETAIL_MODE = 'compare';

const GRIEVANCE_DATA = [];
const INDUSTRY_DATA = {
  kpi: [],
  timeseries: [],
  regions: [],
  industries: [],
  cities: []
};

let donutChartInst = null;
let barChartInst = null;
let compareCatChartInst = null;
let compareSourceChartInst = null;
let detailCompareChartInst = null;
let indCharts = { ts: null, commute: null, region: null, core: null, city: null };

const catMap = {
  '기술지원': { id: 1, sub: '기술혁신과 R&D 역량을 키우는 남양주' },
  '자금지원': { id: 2, sub: '기업의 성장을 뒷받침하는 남양주' },
  '판로개척': { id: 3, sub: '국내외 시장으로 뻗어나가는 남양주' },
  '기업환경개선': { id: 4, sub: '기업하기 좋은 도시 남양주' }
};

// 'sos8220'의 SHA-256 해시값
const TARGET_HASH = "43ca49cf349f794f591fdc429a0801a628dfc7bbf4f5cbcc03c09578136f33d1";

function resizeAllCharts() {
  [
    donutChartInst, barChartInst,
    compareCatChartInst, compareSourceChartInst, detailCompareChartInst,
    indCharts.ts, indCharts.commute, indCharts.region, indCharts.core, indCharts.city
  ].forEach(ch => {
    if (ch && typeof ch.resize === 'function') ch.resize();
  });
}

function toggleSidebar() {
  const sidebar = document.getElementById('sidebar');
  const overlay = document.getElementById('overlay');
  if (!sidebar || !overlay) return;
  if (window.innerWidth <= 768) {
    sidebar.classList.remove('desktop-collapsed');
    sidebar.classList.toggle('open');
    overlay.classList.toggle('show');
  } else {
    sidebar.classList.remove('open');
    overlay.classList.remove('show');
    sidebar.classList.toggle('desktop-collapsed');
    setTimeout(resizeAllCharts, 320);
  }
}

let resizeTimer = null;
let lastIsMobileChart = window.innerWidth < 640;

window.addEventListener('resize', () => {
  const sidebar = document.getElementById('sidebar');
  const overlay = document.getElementById('overlay');
  if (sidebar && overlay) {
    if (window.innerWidth > 768) {
      sidebar.classList.remove('open');
      overlay.classList.remove('show');
    } else {
      sidebar.classList.remove('desktop-collapsed');
    }
  }

  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(() => {
    const nowIsMobileChart = window.innerWidth < 640;
    const indView = document.getElementById('view-industry');
    const isIndActive = indView && !indView.classList.contains('hidden');

    if (nowIsMobileChart !== lastIsMobileChart) {
      lastIsMobileChart = nowIsMobileChart;
      if (isIndActive) {
        renderIndustryTimeseriesCharts();
        renderIndustryComparisonCharts();
        renderIndustryRegionChart();
      }
    }
    resizeAllCharts();
  }, 150);
});

// ==========================================================================
// 보안 인증 (SHA-256)
// ==========================================================================
async function hashPassword(message) {
  const msgBuffer = new TextEncoder('utf-8').encode(message);
  const hashBuffer = await crypto.subtle.digest('SHA-256', msgBuffer);
  const hashArray = Array.from(new Uint8Array(hashBuffer));
  return hashArray.map(b => b.toString(16).padStart(2, '0')).join('');
}

async function verifyPassword() {
  const inputEl = document.getElementById("auth-password");
  if (!inputEl || !inputEl.value.trim()) {
    alert("인증번호를 입력해 주세요.");
    if (inputEl) inputEl.focus();
    return;
  }
  const inputHash = await hashPassword(inputEl.value);

  if (inputHash === TARGET_HASH) {
    document.getElementById('login-screen').classList.add('hidden');
    document.getElementById('app-container').classList.remove('hidden');
    fetchExcelData();
  } else {
    alert("인증번호가 일치하지 않습니다.");
    inputEl.value = "";
    inputEl.focus();
  }
}

// ==========================================================================
// 유틸리티: 사업 키 정규화 및 증감 계산
// ==========================================================================
function makeProjectKey(title) {
  return (title || '').toString().trim().replace(/\s+/g, ' ');
}

function getProjectsByYear(year) {
  return ALL_PROJECTS.filter(p => p.year === Number(year));
}

function buildComparisonList() {
  const prevList = getProjectsByYear(PREV_YEAR);
  const currList = getProjectsByYear(CURR_YEAR);

  const map = new Map();

  // 당해연도(최신) 사업 먼저 등록
  currList.forEach(p => {
    map.set(p.projKey, {
      projKey: p.projKey,
      catId: p.catId,
      catName: p.catName,
      title: p.title,
      shortTitle: p.shortTitle,
      agency: p.finance.agency,
      prev: null,
      curr: p
    });
  });

  // 직전연도 사업 매칭 (없으면 일몰로 추가)
  prevList.forEach(p => {
    if (map.has(p.projKey)) {
      map.get(p.projKey).prev = p;
    } else {
      map.set(p.projKey, {
        projKey: p.projKey,
        catId: p.catId,
        catName: p.catName,
        title: p.title,
        shortTitle: p.shortTitle,
        agency: p.finance.agency,
        prev: p,
        curr: null
      });
    }
  });

  const result = [];
  map.forEach(entry => {
    const prevTotal = entry.prev ? entry.prev.finance.total : 0;
    const currTotal = entry.curr ? entry.curr.finance.total : 0;
    const diff = currTotal - prevTotal;

    let status = '동결';
    if (!entry.prev && entry.curr) status = '신규';
    else if (entry.prev && !entry.curr) status = '일몰';
    else if (diff > 0) status = '증액';
    else if (diff < 0) status = '감액';

    let rateStr = '-';
    if (status === '신규') rateStr = '신규';
    else if (status === '일몰') rateStr = '일몰';
    else if (prevTotal > 0) {
      const r = (diff / prevTotal) * 100;
      rateStr = (r > 0 ? '+' : '') + r.toFixed(1) + '%';
    } else if (diff === 0) {
      rateStr = '0.0%';
    }

    result.push({
      ...entry,
      prevTotal,
      currTotal,
      diff,
      status,
      rateStr
    });
  });

  result.sort((a, b) => a.catId - b.catId || a.title.localeCompare(b.title, 'ko'));
  return result;
}

function getStatusBadgeHtml(status) {
  const map = {
    '신규': 'badge-purple',
    '증액': 'badge-blue',
    '감액': 'badge-red',
    '동결': 'badge-gray',
    '일몰': 'badge-amber'
  };
  return `<span class="box-badge ${map[status] || 'badge-gray'}">${status}</span>`;
}

function formatDeltaText(diff, prevVal) {
  if (diff === 0) return '전년 동결 (0.0%)';
  const sign = diff > 0 ? '▲ +' : '▼ ';
  const uk = (Math.abs(diff) / 100000).toFixed(2);
  const pct = prevVal > 0 ? ` (${diff > 0 ? '+' : ''}${((diff / prevVal) * 100).toFixed(1)}%)` : '';
  return `${sign}${uk}억${pct}`;
}

// ==========================================================================
// 엑셀 파싱 (사업현황 다중연도 + 애로사항 + 산업통계)
// ==========================================================================
function parseBusinessSheet(workbook) {
  if (!workbook.SheetNames.includes('사업현황')) return;
  const bizRows = XLSX.utils.sheet_to_json(workbook.Sheets['사업현황'], { header: 1, defval: '' });
  if (bizRows.length <= 1) return;

  const header0 = (bizRows[0][0] || '').toString().trim();
  const hasYearCol = (header0 === '연도' || header0.includes('연도'));
  const off = hasYearCol ? 1 : 0;

  ALL_PROJECTS.length = 0;
  bizRows.forEach((cols, idx) => {
    if (idx === 0) return;
    const catRaw = (cols[off] || '').toString().trim();
    const titleRaw = (cols[off + 1] || '').toString().trim();
    if (!catRaw || !titleRaw) return;

    const yearVal = hasYearCol ? (parseInt(cols[0]) || 2026) : 2026;
    const catInfo = catMap[catRaw] || { id: 99, sub: '' };
    const totalBudget = parseInt(cols[off + 3]) || 0;

    let parsedPlans = [];
    const planCell = cols[off + 14];
    if (planCell) {
      try { parsedPlans = JSON.parse(planCell); }
      catch (e) {
        parsedPlans = [{ title: '세부 지원내용', budget: (totalBudget > 0 ? totalBudget.toLocaleString() + '천원' : '비예산'), desc: (cols[off + 10] || '-').toString() }];
      }
    } else {
      parsedPlans = [{ title: '세부 지원내용', budget: (totalBudget > 0 ? totalBudget.toLocaleString() + '천원' : '비예산'), desc: (cols[off + 10] || '-').toString() }];
    }

    const projKey = makeProjectKey(titleRaw);
    ALL_PROJECTS.push({
      id: `biz_${yearVal}_${idx}`,
      year: yearVal,
      projKey: projKey,
      catId: catInfo.id,
      catName: catRaw,
      catSub: catInfo.sub,
      title: titleRaw,
      shortTitle: (cols[off + 2] || titleRaw).toString().trim(),
      badge: totalBudget > 0 ? totalBudget.toLocaleString() + '천원' : '비예산',
      finance: {
        total: totalBudget,
        city: parseInt(cols[off + 4]) || 0,
        prov: parseInt(cols[off + 5]) || 0,
        nat: parseInt(cols[off + 6]) || 0,
        fund: parseInt(cols[off + 7]) || 0,
        agency: (cols[off + 8] || '-').toString().trim(),
        matching: (cols[off + 9] || '-').toString().trim()
      },
      desc: (cols[off + 10] || '-').toString().trim(),
      plans: parsedPlans,
      target: (cols[off + 11] || '-').toString().trim(),
      applyInfo: (cols[off + 12] || '-').toString().trim(),
      contact: (cols[off + 13] || '-').toString().trim(),
      docs: {
        official: cols[off + 15] ? cols[off + 15].toString().trim() : '',
        plan: cols[off + 16] ? cols[off + 16].toString().trim() : '',
        status: cols[off + 17] ? cols[off + 17].toString().trim() : ''
      }
    });
  });

  // 연도 목록 추출 및 기본 모드 설정 (로그인 후 첫 화면 = 직전연도 vs 당해연도 비교)
  AVAILABLE_YEARS = [...new Set(ALL_PROJECTS.map(p => p.year))].sort((a, b) => a - b);
  if (AVAILABLE_YEARS.length >= 2) {
    CURR_YEAR = AVAILABLE_YEARS[AVAILABLE_YEARS.length - 1];
    PREV_YEAR = AVAILABLE_YEARS[AVAILABLE_YEARS.length - 2];
    GLOBAL_MODE = 'compare';
    DETAIL_MODE = 'compare';
  } else if (AVAILABLE_YEARS.length === 1) {
    CURR_YEAR = AVAILABLE_YEARS[0];
    PREV_YEAR = AVAILABLE_YEARS[0];
    GLOBAL_MODE = String(CURR_YEAR);
    DETAIL_MODE = String(CURR_YEAR);
  }
}

function inferRegionFromLocation(loc, corp = '') {
  const s = `${loc || ''} ${corp || ''}`;
  const rules = [
    ['화도', ['화도', '녹촌', '차산', '월산', '가곡', '창현', '묵현', '마석', '답내', '금남', '구암']],
    ['진접', ['진접', '부마로', '팔야', '진벌', '내각', '금곡전기', '장현', '연평', '부평']],
    ['진건', ['진건', '용정', '송능', '배양리', '사능', '신월', '진관']],
    ['오남', ['오남', '양지리', '팔현']],
    ['다산', ['다산', '도농', '지금', '빙그레 제1공장', '빙그레 제2공장']],
    ['와부', ['와부', '덕소', '도곡', '율석', '월문', '팔당']],
    ['별내', ['별내', '청학', '용암', '광전', '화접']],
    ['퇴계원', ['퇴계원']],
    ['수동', ['수동', '입석', '지둔', '운수', '송천']],
    ['조안', ['조안', '능내', '진중', '송촌', '삼봉']],
    ['평내', ['평내']],
    ['호평', ['호평']],
    ['금곡', ['금곡동']],
    ['양정', ['양정', '일패', '이패', '삼패']]
  ];
  for (const [reg, kws] of rules) {
    if (kws.some(kw => s.includes(kw))) return reg;
  }
  return '기타';
}

function normalizeGrievanceCategory(raw) {
  const c = (raw || '').toString().trim();
  if (c.startsWith('1.') || c.includes('기업인회') || c.includes('경제단체')) return '1. 기업인회 및 경제단체';
  if (c.startsWith('3.') || c.includes('왕숙') || c.includes('첨단산단') || c.includes('입주')) return '3. 왕숙 도시첨단산단 입주';
  return '2. 개별 기업';
}

function normalizeGrievanceStatus(raw) {
  const st = (raw || '검토').toString().trim().replace(/\s+/g, ' ');
  if (st.includes('장기')) return '장기검토';
  if (st.includes('진행')) return '진행 중';
  if (st.includes('대기')) return '대기';
  if (st.includes('불가')) return '불가';
  if (st.includes('검토')) return '검토';
  return st || '검토';
}

function parseGrievanceWorkbook(workbook) {
  const parsed = [];

  if (workbook.SheetNames.includes('서식별_원문정리')) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets['서식별_원문정리'], { header: 1, defval: '' });
    let sectionIdx = 0;
    let currentCat = '1. 기업인회 및 경제단체';

    rows.forEach((cols) => {
      const bVal = (cols[1] || '').toString().trim();
      const cVal = (cols[2] || '').toString().trim();
      const dVal = (cols[3] || '').toString().trim();
      const eVal = (cols[4] || '').toString().trim();
      const fVal = (cols[5] || '').toString().trim();

      if (bVal === '단체명' || bVal === '기업명') {
        sectionIdx += 1;
        if (sectionIdx === 1) currentCat = '1. 기업인회 및 경제단체';
        else if (sectionIdx === 2) currentCat = '2. 개별 기업';
        else if (sectionIdx === 3) currentCat = '3. 왕숙 도시첨단산단 입주';
        return;
      }

      if (!bVal || bVal.startsWith('□') || bVal.startsWith('※')) return;

      parsed.push({
        year: 2026,
        category: currentCat,
        corpName: bVal,
        location: cVal || '-',
        region: inferRegionFromLocation(cVal, bVal),
        grievanceContent: dVal || '-',
        processContent: eVal || '-',
        rawStatus: normalizeGrievanceStatus(fVal)
      });
    });
    if (parsed.length > 0) return parsed;
  }

  if (workbook.SheetNames.includes('애로사항')) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets['애로사항'], { header: 1, defval: '' });
    if (rows.length > 1) {
      const h0 = (rows[0][0] || '').toString().trim();
      const hasYearCol = (h0 === '연도' || h0.includes('연도'));
      const isV6Format = hasYearCol || h0 === '구분';
      const off = hasYearCol ? 1 : 0;

      rows.forEach((cols, idx) => {
        if (idx === 0) return;
        if (isV6Format) {
          const corpVal = (cols[off + 2] || '').toString().trim();
          if (!corpVal) return;
          const locVal = (cols[off + 3] || '-').toString().trim();
          const regVal = (cols[off + 4] || '').toString().trim() || inferRegionFromLocation(locVal, corpVal);
          parsed.push({
            year: hasYearCol ? (parseInt(cols[0]) || 2026) : 2026,
            category: normalizeGrievanceCategory(cols[off]),
            corpName: corpVal,
            location: locVal,
            region: regVal,
            grievanceContent: (cols[off + 5] || '-').toString().trim(),
            processContent: (cols[off + 6] || '-').toString().trim(),
            rawStatus: normalizeGrievanceStatus(cols[off + 7])
          });
        } else {
          if (!cols[0] && !cols[1]) return;
          const corpVal = (cols[1] || cols[0] || '-').toString().trim();
          const locVal = (cols[2] || '-').toString().trim();
          const regVal = (cols[3] || '').toString().trim() || inferRegionFromLocation(locVal, corpVal);
          parsed.push({
            year: 2026,
            category: normalizeGrievanceCategory(cols[4]),
            corpName: corpVal,
            location: locVal,
            region: regVal,
            grievanceContent: (cols[5] || '-').toString().trim(),
            processContent: (cols[7] || cols[6] || '-').toString().trim(),
            rawStatus: normalizeGrievanceStatus(cols[8])
          });
        }
      });
    }
    if (parsed.length > 0) return parsed;
  }

  return parsed;
}

function parseIndustrySheets(workbook) {
  if (workbook.SheetNames.includes('산업_요약KPI')) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets['산업_요약KPI'], { header: 1 });
    INDUSTRY_DATA.kpi = rows.slice(1).filter(r => r[0]).map(r => ({
      name: r[0] || '',
      value: r[1] !== undefined ? r[1] : '-',
      unit: r[2] || '',
      delta: r[3] || '',
      date: r[4] || '',
      desc: r[5] || ''
    }));
  }
  if (workbook.SheetNames.includes('산업_시계열')) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets['산업_시계열'], { header: 1 });
    INDUSTRY_DATA.timeseries = rows.slice(1).filter(r => r[0]).map(r => ({
      period: String(r[0]),
      corps: Number(r[1]) || 0,
      workers: Number(r[2]) || 0,
      nyjWorkers: Number(r[3]) || 0,
      otherWorkers: Number(r[4]) || 0,
      otherRatio: Number(r[5]) || 0
    }));
  }
  if (workbook.SheetNames.includes('산업_읍면동')) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets['산업_읍면동'], { header: 1 });
    INDUSTRY_DATA.regions = rows.slice(1).filter(r => r[0]).map(r => ({
      name: String(r[0]),
      활동기업수: Number(r[1]) || 0,
      법인수: Number(r[2]) || 0,
      개인사업자수: Number(r[3]) || 0,
      종사자수: Number(r[4]) || 0,
      남양주근무비중: Number(r[5]) || 0,
      타시군근무비중: Number(r[6]) || 0,
      신설집중도: Number(r[7]) || 0,
      공장수: Number(r[8]) || 0,
      공장증감: Number(r[9]) || 0,
      종업원증감: Number(r[10]) || 0
    }));
  }
  if (workbook.SheetNames.includes('산업_핵심업종')) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets['산업_핵심업종'], { header: 1 });
    INDUSTRY_DATA.industries = rows.slice(1).filter(r => r[0]).map(r => ({
      name: String(r[0]),
      corps: Number(r[1]) || 0,
      corpDelta: Number(r[2]) || 0,
      workers: Number(r[3]) || 0,
      workerDelta: Number(r[4]) || 0,
      topRegion: r[5] || '-'
    }));
  }
  if (workbook.SheetNames.includes('산업_시군비교')) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets['산업_시군비교'], { header: 1 });
    INDUSTRY_DATA.cities = rows.slice(1).filter(r => r[0]).map(r => ({
      name: String(r[0]),
      corps: Number(r[1]) || 0,
      growth: Number(r[2]) || 0,
      mfgRatio: Number(r[3]) || 0,
      newRate: Number(r[4]) || 0,
      closeRate: Number(r[5]) || 0,
      avgEmp: Number(r[6]) || 0,
      techCorps: Number(r[7]) || 0
    }));
  }
}

async function fetchExcelData() {
  try {
    const res = await fetch('./data.xlsx?v=' + new Date().getTime());
    if (!res.ok) throw new Error('data.xlsx를 불러올 수 없습니다.');
    const arrayBuffer = await res.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: 'array' });

    parseBusinessSheet(workbook);

    const parsedGrievances = parseGrievanceWorkbook(workbook);
    if (parsedGrievances.length > 0) {
      GRIEVANCE_DATA.length = 0;
      GRIEVANCE_DATA.push(...parsedGrievances);
    }

    parseIndustrySheets(workbook);
  } catch (e) {
    console.error("데이터 로드 실패:", e);
  }

  populateYearDropdowns();
  renderAllDashboardViews();
  updateGrievanceFilters();
  renderGrievanceTables(GRIEVANCE_DATA);
  renderIndustryView();
  switchView('dashboard');
}

// ==========================================================================
// 연도·비교 드롭다운 제어 (우측 상단 + 개별 사업 상세)
// ==========================================================================
function buildYearModeOptionsHtml() {
  let html = '';
  if (AVAILABLE_YEARS.length >= 2) {
    html += `<option value="compare">📊 ${PREV_YEAR} vs ${CURR_YEAR} 비교</option>`;
  }
  [...AVAILABLE_YEARS].reverse().forEach(yr => {
    html += `<option value="${yr}">📅 ${yr}년 현황</option>`;
  });
  return html;
}

function populateYearDropdowns() {
  const optHtml = buildYearModeOptionsHtml();
  const globalSel = document.getElementById('globalYearMode');
  const detailSel = document.getElementById('detailYearMode');
  if (globalSel) {
    globalSel.innerHTML = optHtml;
    globalSel.value = GLOBAL_MODE;
  }
  if (detailSel) {
    detailSel.innerHTML = optHtml;
    detailSel.value = DETAIL_MODE;
  }
}

function handleGlobalYearModeChange(newMode) {
  GLOBAL_MODE = newMode;
  DETAIL_MODE = newMode;
  const detailSel = document.getElementById('detailYearMode');
  if (detailSel) detailSel.value = newMode;

  renderSidebarMenu();
  updateSidebarBudgets();

  if (CURRENT_VIEW === 'dashboard') {
    renderDashboardForMode();
    updateHeaderMeta('dashboard');
  } else if (CURRENT_VIEW === 'project-detail' && ACTIVE_PROJECT_KEY) {
    renderProjectDetailForMode();
  }
}

function handleDetailYearModeChange(newMode) {
  DETAIL_MODE = newMode;
  GLOBAL_MODE = newMode;
  const globalSel = document.getElementById('globalYearMode');
  if (globalSel) globalSel.value = newMode;

  renderSidebarMenu();
  updateSidebarBudgets();
  if (ACTIVE_PROJECT_KEY) {
    renderProjectDetailForMode();
  }
}

function renderAllDashboardViews() {
  updateSidebarBudgets();
  renderSidebarMenu();
  renderDashboardForMode();
}

// ==========================================================================
// 사이드바 렌더링 (연도·비교 모드 연동)
// ==========================================================================
function updateSidebarBudgets() {
  const targetYear = (GLOBAL_MODE === 'compare') ? CURR_YEAR : Number(GLOBAL_MODE);
  const list = getProjectsByYear(targetYear);

  let total = 0;
  const catBudgets = { 1: 0, 2: 0, 3: 0, 4: 0 };
  list.forEach(p => {
    total += p.finance.total;
    if (catBudgets[p.catId] !== undefined) catBudgets[p.catId] += p.finance.total;
  });

  const toUkShort = v => (v / 100000).toFixed(2) + '억';
  const setTxt = (id, val) => { const e = document.getElementById(id); if (e) e.innerText = val; };

  setTxt('sidebar-dash-label', GLOBAL_MODE === 'compare' ? `📊 ${PREV_YEAR}·${CURR_YEAR} 예산 비교` : `📊 ${targetYear} 시책 총괄`);
  setTxt('sidebar-total-budget', toUkShort(total));
  setTxt('sidebar-cat1-budget', toUkShort(catBudgets[1]));
  setTxt('sidebar-cat2-budget', toUkShort(catBudgets[2]));
  setTxt('sidebar-cat3-budget', toUkShort(catBudgets[3]));
  setTxt('sidebar-cat4-budget', toUkShort(catBudgets[4]));

  const catCounts = { 1: 0, 2: 0, 3: 0, 4: 0 };
  list.forEach(p => { if (catCounts[p.catId] !== undefined) catCounts[p.catId]++; });
  setTxt('sidebar-cat1-title', `1. 기술지원 (${catCounts[1]}개)`);
  setTxt('sidebar-cat2-title', `2. 자금지원 (${catCounts[2]}개)`);
  setTxt('sidebar-cat3-title', `3. 판로개척 (${catCounts[3]}개)`);
  setTxt('sidebar-cat4-title', `4. 기업환경개선 (${catCounts[4]}개)`);
}

function renderSidebarMenu() {
  const isCompare = (GLOBAL_MODE === 'compare');
  const targetYear = isCompare ? CURR_YEAR : Number(GLOBAL_MODE);

  const prevKeys = new Set(getProjectsByYear(targetYear - 1).map(p => p.projKey));
  const hasPrevYear = AVAILABLE_YEARS.includes(targetYear - 1);

  const items = isCompare
    ? buildComparisonList().map(c => ({
        projKey: c.projKey,
        catId: c.catId,
        title: c.title,
        shortTitle: c.shortTitle,
        badge: c.status === '일몰' ? '일몰' : (c.curr ? c.curr.badge : '-'),
        isSunset: c.status === '일몰',
        isNew: c.status === '신규'
      }))
    : getProjectsByYear(targetYear).map(p => ({
        projKey: p.projKey,
        catId: p.catId,
        title: p.title,
        shortTitle: p.shortTitle,
        badge: p.badge,
        isSunset: false,
        isNew: hasPrevYear && !prevKeys.has(p.projKey)
      }));

  const safeKeyAttr = k => k.replace(/'/g, "\\'");
  const makeNavItem = (p, badgeBgColor) => `
    <li role="button" tabindex="0" class="nav-item sub-item ${ACTIVE_PROJECT_KEY === p.projKey && CURRENT_VIEW === 'project-detail' ? 'active' : ''}" data-proj-key="${p.projKey}" onclick="openProjectDetailByKey('${safeKeyAttr(p.projKey)}')" onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();openProjectDetailByKey('${safeKeyAttr(p.projKey)}');}">
      <span class="sub-item-name" title="${p.title}">${p.isNew ? '<span style="background:#a855f7;color:#fff;font-size:0.65rem;padding:1px 4px;border-radius:4px;margin-right:4px;font-weight:800;">신규</span>' : ''}${p.shortTitle}</span>
      <span class="nav-badge" style="background:${p.isSunset ? '#64748b' : badgeBgColor}; color:#fff;">${p.badge}</span>
    </li>
  `;

  const setHTML = (id, html) => { const e = document.getElementById(id); if (e) e.innerHTML = html; };
  setHTML('dynamic-nav-cat1', items.filter(p => p.catId === 1).map(p => makeNavItem(p, '#2563eb')).join(''));
  setHTML('dynamic-nav-cat2', items.filter(p => p.catId === 2).map(p => makeNavItem(p, '#7c3aed')).join(''));
  setHTML('dynamic-nav-cat3', items.filter(p => p.catId === 3).map(p => makeNavItem(p, '#059669')).join(''));
  setHTML('dynamic-nav-cat4', items.filter(p => p.catId === 4).map(p => makeNavItem(p, '#d97706')).join(''));
}

// ==========================================================================
// 대시보드 렌더링 (비교 모드 vs 단일 연도 모드)
// ==========================================================================
function renderDashboardForMode() {
  const cmpPanel = document.getElementById('dashboard-compare-panel');
  const singlePanel = document.getElementById('dashboard-single-panel');
  if (!cmpPanel || !singlePanel) return;

  if (GLOBAL_MODE === 'compare' && AVAILABLE_YEARS.length >= 2) {
    cmpPanel.classList.remove('hidden');
    singlePanel.classList.add('hidden');
    renderCompareDashboard();
  } else {
    cmpPanel.classList.add('hidden');
    singlePanel.classList.remove('hidden');
    const yr = (GLOBAL_MODE === 'compare') ? CURR_YEAR : Number(GLOBAL_MODE);
    renderSingleYearDashboard(yr);
  }
}

// --- 1-A. 연도별 예산 비교 대시보드 ---
function renderCompareDashboard() {
  const prevList = getProjectsByYear(PREV_YEAR);
  const currList = getProjectsByYear(CURR_YEAR);
  const cmpList = buildComparisonList();

  const sumBy = (list, fn) => list.reduce((acc, p) => acc + fn(p), 0);
  const prevTotal = sumBy(prevList, p => p.finance.total);
  const currTotal = sumBy(currList, p => p.finance.total);
  const prevCity = sumBy(prevList, p => p.finance.city + p.finance.fund);
  const currCity = sumBy(currList, p => p.finance.city + p.finance.fund);
  const prevProv = sumBy(prevList, p => p.finance.prov);
  const currProv = sumBy(currList, p => p.finance.prov);

  const toUk = v => (v / 100000).toFixed(2) + '억원';
  const setTxt = (id, val) => { const e = document.getElementById(id); if (e) e.innerText = val; };

  setTxt('compare-banner-title', `${PREV_YEAR}년 vs ${CURR_YEAR}년 기업 지원시책 예산 비교`);
  setTxt('compare-banner-desc', `${PREV_YEAR}년(${prevList.length}개 사업, ${toUk(prevTotal)}) 대비 ${CURR_YEAR}년(${currList.length}개 사업, ${toUk(currTotal)}) 예산 증감 및 변동 현황`);
  setTxt('cmp-curr-label', `${CURR_YEAR}년 총 지원예산`);
  setTxt('cmp-curr-total', toUk(currTotal));
  setTxt('cmp-total-delta', formatDeltaText(currTotal - prevTotal, prevTotal));
  setTxt('cmp-curr-city', toUk(currCity));
  setTxt('cmp-city-delta', formatDeltaText(currCity - prevCity, prevCity));
  setTxt('cmp-curr-prov', toUk(currProv));
  setTxt('cmp-prov-delta', formatDeltaText(currProv - prevProv, prevProv));

  setTxt('compare-chart-heading', `📊 ${PREV_YEAR}년 vs ${CURR_YEAR}년 분야·재원 예산 비교 시각화`);
  setTxt('cmp-th-prev', `${PREV_YEAR}년(천원)`);
  setTxt('cmp-th-curr', `${CURR_YEAR}년(천원)`);

  // 변동 상태 요약 카드
  const counts = { '전체': cmpList.length, '신규': 0, '증액': 0, '감액': 0, '동결': 0, '일몰': 0 };
  cmpList.forEach(c => { if (counts[c.status] !== undefined) counts[c.status]++; });

  const statusMeta = [
    { key: 'all', label: '전체 사업', cnt: counts['전체'], color: 'var(--primary)' },
    { key: '신규', label: '신규 사업', cnt: counts['신규'], color: '#7c3aed' },
    { key: '증액', label: '예산 증액', cnt: counts['증액'], color: '#003894' },
    { key: '감액', label: '예산 감액', cnt: counts['감액'], color: '#dc2626' },
    { key: '동결', label: '예산 동결', cnt: counts['동결'], color: '#64748b' },
    { key: '일몰', label: '일몰(종료)', cnt: counts['일몰'], color: '#d97706' }
  ];

  const sumBox = document.getElementById('compare-status-summary');
  if (sumBox) {
    sumBox.innerHTML = statusMeta.map(m => `
      <div class="content-box" role="button" tabindex="0" style="text-align:center; padding:12px; cursor:pointer; border-top-color:${m.color};" onclick="document.getElementById('compareStatusFilter').value='${m.key}'; renderCompareTable();" onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();document.getElementById('compareStatusFilter').value='${m.key}';renderCompareTable();}">
        <div style="font-size:0.78rem; font-weight:700; color:var(--text-muted);">${m.label}</div>
        <div style="font-size:1.3rem; font-weight:800; color:${m.color}; margin-top:2px;">${m.cnt}건</div>
      </div>
    `).join('');
  }

  renderCompareCharts(prevList, currList);
  renderCompareTable();
}

function renderCompareCharts(prevList, currList) {
  if (compareCatChartInst) compareCatChartInst.destroy();
  if (compareSourceChartInst) compareSourceChartInst.destroy();

  const catLabels = ['기술지원', '자금지원', '판로개척', '기업환경개선'];
  const sumCat = (list, catId) => list.filter(p => p.catId === catId).reduce((a, b) => a + b.finance.total, 0) / 100000;

  const prevCats = [1, 2, 3, 4].map(id => Number(sumCat(prevList, id).toFixed(2)));
  const currCats = [1, 2, 3, 4].map(id => Number(sumCat(currList, id).toFixed(2)));

  Chart.defaults.font.family = "'Pretendard', sans-serif";
  Chart.defaults.color = "#334155";

  const ctx1 = document.getElementById('compareCatBarChart');
  if (ctx1) {
    compareCatChartInst = new Chart(ctx1.getContext('2d'), {
      type: 'bar',
      data: {
        labels: catLabels,
        datasets: [
          { label: `${PREV_YEAR}년`, data: prevCats, backgroundColor: '#94a3b8', borderRadius: 5 },
          { label: `${CURR_YEAR}년`, data: currCats, backgroundColor: '#003894', borderRadius: 5 }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          x: { grid: { display: false } },
          y: { ticks: { callback: v => v + '억' } }
        },
        plugins: {
          legend: { position: 'top', labels: { boxWidth: 12, font: { size: 12, weight: 'bold' } } }
        }
      }
    });
  }

  const sumSrc = (list) => [
    Number((list.reduce((a, b) => a + b.finance.city, 0) / 100000).toFixed(2)),
    Number((list.reduce((a, b) => a + b.finance.prov, 0) / 100000).toFixed(2)),
    Number((list.reduce((a, b) => a + b.finance.nat + b.finance.fund, 0) / 100000).toFixed(2))
  ];

  const ctx2 = document.getElementById('compareSourceBarChart');
  if (ctx2) {
    compareSourceChartInst = new Chart(ctx2.getContext('2d'), {
      type: 'bar',
      data: {
        labels: ['시비', '도비', '국비·기금'],
        datasets: [
          { label: `${PREV_YEAR}년`, data: sumSrc(prevList), backgroundColor: '#cbd5e1', borderRadius: 5 },
          { label: `${CURR_YEAR}년`, data: sumSrc(currList), backgroundColor: '#00a760', borderRadius: 5 }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          x: { grid: { display: false } },
          y: { ticks: { callback: v => v + '억' } }
        },
        plugins: {
          legend: { position: 'top', labels: { boxWidth: 12, font: { size: 12, weight: 'bold' } } }
        }
      }
    });
  }
}

function renderCompareTable() {
  const tbody = document.getElementById('compare-tbody');
  if (!tbody) return;

  const q = (document.getElementById('compareSearch')?.value || '').toLowerCase().trim();
  const cat = document.getElementById('compareCatFilter')?.value || 'all';
  const st = document.getElementById('compareStatusFilter')?.value || 'all';

  const cmpList = buildComparisonList();
  const filtered = cmpList.filter(c => {
    const matchCat = (cat === 'all' || c.catName === cat);
    const matchSt = (st === 'all' || c.status === st);
    const matchQ = !q || [c.title, c.shortTitle, c.catName, c.agency].some(v => (v || '').toLowerCase().includes(q));
    return matchCat && matchSt && matchQ;
  });

  if (filtered.length === 0) {
    tbody.innerHTML = `<tr><td colspan="8" style="text-align:center; padding:26px; color:#94a3b8;">조건에 해당하는 사업이 없습니다.</td></tr>`;
  } else {
    const safeKeyAttr = k => k.replace(/'/g, "\\'");
    tbody.innerHTML = filtered.map(c => {
      const catBadge = c.catId === 2 ? 'badge-purple' : c.catId === 3 ? 'badge-green' : c.catId === 4 ? 'badge-amber' : 'badge-blue';
      const diffCls = c.diff > 0 ? 'delta-up' : c.diff < 0 ? 'delta-down' : 'delta-same';
      const diffText = c.diff > 0 ? `+${c.diff.toLocaleString()}` : c.diff.toLocaleString();
      return `
        <tr>
          <td><span class="box-badge ${catBadge}">${c.catName}</span></td>
          <td class="sticky-col" style="font-weight:800; color:var(--text);">${c.title}</td>
          <td style="text-align:right; color:#475569;">${c.prev ? c.prevTotal.toLocaleString() : '-'}</td>
          <td style="text-align:right; font-weight:800; color:var(--primary);">${c.curr ? c.currTotal.toLocaleString() : '-'}</td>
          <td style="text-align:right;" class="${diffCls}">${diffText}</td>
          <td style="text-align:right;" class="${diffCls}">${c.rateStr}</td>
          <td style="text-align:center;">${getStatusBadgeHtml(c.status)}</td>
          <td style="text-align:center;">
            <button type="button" class="btn-outline btn-xs" style="color:var(--primary); border-color:var(--primary-light); background:#f0f7ff;" onclick="openProjectDetailByKey('${safeKeyAttr(c.projKey)}')">상세 비교 →</button>
          </td>
        </tr>
      `;
    }).join('');
  }

  const cntEl = document.getElementById('compareResultCount');
  if (cntEl) cntEl.innerText = `총 ${filtered.length}개 사업`;
}

// --- 1-B. 단일 연도 현황 대시보드 ---
function renderSingleYearDashboard(year) {
  const list = getProjectsByYear(year);
  const prevMap = new Map();
  if (AVAILABLE_YEARS.includes(year - 1)) {
    getProjectsByYear(year - 1).forEach(p => prevMap.set(p.projKey, p.finance.total));
  }

  let total = 0, cityFund = 0, prov = 0;
  list.forEach(p => {
    total += p.finance.total;
    cityFund += (p.finance.city + p.finance.fund);
    prov += p.finance.prov;
  });

  const toUk = v => (v / 100000).toFixed(2) + '억원';
  const setTxt = (id, val) => { const e = document.getElementById(id); if (e) e.innerText = val; };
  setTxt('banner-total-budget', toUk(total));
  setTxt('banner-city-budget', toUk(cityFund));
  setTxt('banner-prov-budget', toUk(prov));
  setTxt('banner-total-count', `${year}년 남양주시 4대 분야 ${list.length}개 대표 시책 예산액 총 ${total.toLocaleString()}천원 편성 현황`);
  setTxt('single-chart-heading', `📊 ${year}년 기업지원시책 분야별 예산 및 재원 배분 시각화`);

  const grid = document.getElementById('searchableCardsGrid');
  if (grid) {
    const safeKeyAttr = k => k.replace(/'/g, "\\'");
    grid.innerHTML = list.map(p => {
      const badgeClass = p.catId === 2 ? 'badge-purple' : p.catId === 3 ? 'badge-green' : p.catId === 4 ? 'badge-amber' : 'badge-blue';
      const topColor = p.catId === 2 ? '#7c3aed' : p.catId === 3 ? '#059669' : p.catId === 4 ? '#d97706' : 'var(--primary-light)';

      let yoyBadge = '';
      if (AVAILABLE_YEARS.includes(year - 1)) {
        if (!prevMap.has(p.projKey)) {
          yoyBadge = `<span class="box-badge badge-purple" style="margin-left:4px;">신규</span>`;
        } else {
          const d = p.finance.total - prevMap.get(p.projKey);
          if (d > 0) yoyBadge = `<span class="box-badge badge-blue" style="margin-left:4px;">▲ +${d.toLocaleString()}</span>`;
          else if (d < 0) yoyBadge = `<span class="box-badge badge-red" style="margin-left:4px;">▼ ${d.toLocaleString()}</span>`;
        }
      }

      return `
        <div class="content-box searchable-card" style="border-top-color:${topColor};" data-category="${p.catName}">
          <div class="box-header">
            <span class="box-title" style="color:var(--primary);">${p.title}</span>
            <div style="display:flex; align-items:center; flex-wrap:wrap; justify-content:flex-end; gap:4px;">
              <span class="box-badge ${badgeClass}">${p.badge}</span>${yoyBadge}
            </div>
          </div>
          <div class="box-desc">• ${p.desc}</div>
          <div style="font-size:0.78rem; color:#64748b; margin-bottom:10px;">
            <b>수행기관:</b> ${p.finance.agency} | <b>분야:</b> ${p.catName}
          </div>
          <button type="button" class="btn-outline" style="width:100%; background:#f0f7ff; color:var(--primary); border-color:var(--primary-light);" onclick="openProjectDetailByKey('${safeKeyAttr(p.projKey)}')">
            상세내용 및 연도별 비교 &rarr;
          </button>
        </div>
      `;
    }).join('');
  }

  filterDashboard();
  initSingleYearCharts(list);
}

function initSingleYearCharts(list) {
  if (donutChartInst) donutChartInst.destroy();
  if (barChartInst) barChartInst.destroy();

  const catBudgets = { 1: 0, 2: 0, 3: 0, 4: 0 };
  const catCity = { 1: 0, 2: 0, 3: 0, 4: 0 };
  const catProv = { 1: 0, 2: 0, 3: 0, 4: 0 };
  const catNatFund = { 1: 0, 2: 0, 3: 0, 4: 0 };

  list.forEach(p => {
    if (catBudgets[p.catId] === undefined) return;
    catBudgets[p.catId] += p.finance.total;
    catCity[p.catId] += p.finance.city;
    catProv[p.catId] += p.finance.prov;
    catNatFund[p.catId] += (p.finance.nat + p.finance.fund);
  });

  const totalOverall = Object.values(catBudgets).reduce((a, b) => a + b, 0);
  const chartDesc = document.getElementById('chart-donut-desc');
  if (chartDesc) chartDesc.innerText = `총 ${(totalOverall / 100000).toFixed(2)}억원 기준`;

  Chart.defaults.font.family = "'Pretendard', sans-serif";
  Chart.defaults.color = "#334155";

  const donutCtx = document.getElementById('categoryDonutChart');
  if (donutCtx) {
    donutChartInst = new Chart(donutCtx.getContext('2d'), {
      type: 'doughnut',
      data: {
        labels: ['1. 기술지원', '2. 자금지원', '3. 판로개척', '4. 기업환경개선'],
        datasets: [{
          data: [catBudgets[1], catBudgets[2], catBudgets[3], catBudgets[4]],
          backgroundColor: ['#003894', '#009fe3', '#00a760', '#ef7d00'],
          borderWidth: 3,
          borderColor: '#ffffff',
          hoverOffset: 8
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { position: 'bottom', labels: { boxWidth: 12, padding: 14, font: { size: 12, weight: 'bold' } } },
          tooltip: {
            callbacks: {
              label: function(ctx) {
                const val = ctx.raw;
                const pct = totalOverall > 0 ? ((val / totalOverall) * 100).toFixed(1) : '0.0';
                return ` ${ctx.label}: ${(val / 100000).toFixed(2)}억원 (${pct}%)`;
              }
            }
          }
        },
        cutout: '65%'
      }
    });
  }

  const barCtx = document.getElementById('categoryBarChart');
  if (barCtx) {
    barChartInst = new Chart(barCtx.getContext('2d'), {
      type: 'bar',
      data: {
        labels: ['기술지원', '자금지원', '판로개척', '기업환경개선'],
        datasets: [
          { label: '시비', data: [catCity[1] / 100000, catCity[2] / 100000, catCity[3] / 100000, catCity[4] / 100000], backgroundColor: '#003894', borderRadius: 5 },
          { label: '도비', data: [catProv[1] / 100000, catProv[2] / 100000, catProv[3] / 100000, catProv[4] / 100000], backgroundColor: '#00a760', borderRadius: 5 },
          { label: '국비/기금', data: [catNatFund[1] / 100000, catNatFund[2] / 100000, catNatFund[3] / 100000, catNatFund[4] / 100000], backgroundColor: '#ef7d00', borderRadius: 5 }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          x: { stacked: true, grid: { display: false } },
          y: { stacked: true, ticks: { callback: v => v + '억' } }
        },
        plugins: {
          legend: { position: 'top', labels: { boxWidth: 12, font: { size: 12, weight: 'bold' } } }
        }
      }
    });
  }
}

function filterDashboard() {
  const q = (document.getElementById('dashboardSearch')?.value || '').toLowerCase().trim();
  const cat = document.getElementById('categoryFilter')?.value || 'all';
  let count = 0;
  document.querySelectorAll('.searchable-card').forEach(card => {
    const cardCat = card.getAttribute('data-category');
    const match = (!q || card.innerText.toLowerCase().includes(q)) && (cat === 'all' || cardCat === cat);
    card.style.display = match ? 'flex' : 'none';
    if (match) count++;
  });
  const cntEl = document.getElementById('searchResultCount');
  if (cntEl) cntEl.innerText = `총 ${count}개 사업 표시 중`;
}

function syncSidebarSearch(val) {
  const dashInput = document.getElementById('dashboardSearch');
  if (dashInput) dashInput.value = val;
  const cmpInput = document.getElementById('compareSearch');
  if (cmpInput) cmpInput.value = val;

  if (GLOBAL_MODE === 'compare') renderCompareTable();
  else filterDashboard();

  const q = val.toLowerCase().trim();
  document.querySelectorAll('.nav-item.sub-item').forEach(el => {
    const text = (el.innerText + ' ' + (el.getAttribute('data-proj-key') || '')).toLowerCase();
    el.style.display = (!q || text.includes(q)) ? 'flex' : 'none';
  });
}

// ==========================================================================
// 뷰 전환 및 헤더 메타 업데이트
// ==========================================================================
function updateHeaderMeta(viewId) {
  const yrTitle = GLOBAL_MODE === 'compare'
    ? `${PREV_YEAR} vs ${CURR_YEAR} 기업 지원시책 예산 비교`
    : `${GLOBAL_MODE}년 남양주시 기업 지원시책 종합 대시보드`;
  const yrDesc = GLOBAL_MODE === 'compare'
    ? `${PREV_YEAR}년 대비 ${CURR_YEAR}년 예산 증감·신규·일몰 현황 및 4대 분야 종합 비교`
    : `${GLOBAL_MODE}년 기술지원·자금지원·판로개척·기업환경개선 4대 분야 사업 및 예산액 현황`;

  const meta = {
    'dashboard': { title: yrTitle, desc: yrDesc },
    'industry': { title: '📈 남양주시 산업 구조·기업 현황', desc: '기업·고용 41개월 및 공장등록 6개 반기 데이터 기반 종합 분석' },
    'grievance': { title: '💬 기업애로사항 접수·관리', desc: '2026 v6 양식 기준 분야별·상태별·지역별 건의사항 및 추진 현황을 조회합니다.' },
    'manual': { title: '📖 업무매뉴얼', desc: '맞춤형 기업애로 해결사업(e호조) 및 기업환경개선사업(보탬e) 업무 지침 가이드' },
    'project-detail': { title: '사업 상세정보', desc: '해당 시책의 연도별 비교, 세부 추진계획 및 관련 문서를 관리합니다.' }
  };

  if (meta[viewId]) {
    const titleEl = document.getElementById('view-title');
    const descEl = document.getElementById('view-desc');
    if (titleEl) titleEl.innerText = meta[viewId].title;
    if (descEl) descEl.innerText = meta[viewId].desc;
  }
}

function switchView(viewId) {
  CURRENT_VIEW = viewId;
  document.querySelectorAll('.view-panel').forEach(el => el.classList.add('hidden'));
  document.querySelectorAll('.nav-item').forEach(el => el.classList.remove('active'));

  const target = document.getElementById(`view-${viewId}`);
  if (target) target.classList.remove('hidden');

  const activeNav = document.getElementById(`nav-${viewId}`);
  if (activeNav) activeNav.classList.add('active');

  updateHeaderMeta(viewId);

  if (viewId === 'dashboard') {
    renderDashboardForMode();
  } else if (viewId === 'industry') {
    renderIndustryView();
  }

  if (window.innerWidth <= 768) {
    const sidebar = document.getElementById('sidebar');
    const overlay = document.getElementById('overlay');
    if (sidebar) sidebar.classList.remove('open');
    if (overlay) overlay.classList.remove('show');
  }
}

// ==========================================================================
// 개별 사업 상세 화면 (연도별 비교 드롭다운 지원)
// ==========================================================================
function openProjectDetailByKey(projKey) {
  ACTIVE_PROJECT_KEY = projKey;
  DETAIL_MODE = GLOBAL_MODE;

  const detailSel = document.getElementById('detailYearMode');
  if (detailSel) detailSel.value = DETAIL_MODE;

  switchView('project-detail');
  document.querySelectorAll('.nav-item.sub-item').forEach(el => {
    el.classList.toggle('active', el.getAttribute('data-proj-key') === projKey);
  });

  renderProjectDetailForMode();
}

function renderProjectDetailForMode() {
  const prevProj = ALL_PROJECTS.find(p => p.projKey === ACTIVE_PROJECT_KEY && p.year === PREV_YEAR) || null;
  const currProj = ALL_PROJECTS.find(p => p.projKey === ACTIVE_PROJECT_KEY && p.year === CURR_YEAR) || null;
  const baseProj = currProj || prevProj || ALL_PROJECTS.find(p => p.projKey === ACTIVE_PROJECT_KEY);
  if (!baseProj) return;

  const setTxt = (id, val) => { const e = document.getElementById(id); if (e) e.innerText = val; };
  const cmpPanel = document.getElementById('detail-compare-panel');
  const singlePanel = document.getElementById('detail-single-panel');

  if (DETAIL_MODE === 'compare' && AVAILABLE_YEARS.length >= 2) {
    cmpPanel.classList.remove('hidden');
    singlePanel.classList.add('hidden');

    setTxt('view-title', `${baseProj.title} (${PREV_YEAR} vs ${CURR_YEAR} 비교)`);
    setTxt('view-desc', `${baseProj.catName} - ${baseProj.catSub} | 연도별 예산·추진계획 비교`);
    setTxt('detail-proj-desc', baseProj.desc);
    setTxt('detail-proj-agency', baseProj.finance.agency);

    renderDetailComparePanel(prevProj, currProj);
  } else {
    cmpPanel.classList.add('hidden');
    singlePanel.classList.remove('hidden');

    const yr = (DETAIL_MODE === 'compare') ? CURR_YEAR : Number(DETAIL_MODE);
    const yrProj = ALL_PROJECTS.find(p => p.projKey === ACTIVE_PROJECT_KEY && p.year === yr);

    if (!yrProj) {
      setTxt('view-title', `${baseProj.title} (${yr}년 미편성)`);
      setTxt('view-desc', `${yr}년에는 편성되지 않은 사업입니다. 상단 드롭다운에서 다른 연도 또는 비교 모드를 선택하세요.`);
      setTxt('detail-proj-desc', `${yr}년 예산에 포함되지 않은 사업입니다.`);
      setTxt('detail-proj-agency', '-');
      ['fin-total', 'fin-city', 'fin-prov', 'fin-nat', 'fin-matching', 'fin-exec'].forEach(id => setTxt(id, '-'));
      const planEl = document.getElementById('detail-tab-plan');
      if (planEl) planEl.innerHTML = `<div class="content-box" style="grid-column:1/-1; text-align:center; color:#64748b;">${yr}년 데이터가 없습니다.</div>`;
      const histEl = document.getElementById('detail-history-custom');
      if (histEl) histEl.innerHTML = `<div style="padding:18px; color:#64748b; text-align:center;">${yr}년 데이터가 없습니다.</div>`;
      const attEl = document.getElementById('detail-attachments-container');
      if (attEl) attEl.innerHTML = '';
      return;
    }

    setTxt('view-title', `${yrProj.title} (${yr}년)`);
    setTxt('view-desc', `${yrProj.catName} - ${yrProj.catSub} | ${yrProj.desc}`);
    setTxt('detail-proj-desc', yrProj.desc);
    setTxt('detail-proj-agency', yrProj.finance.agency);

    renderDetailSinglePanel(yrProj);
  }
}

function renderDetailComparePanel(prevProj, currProj) {
  const prevTotal = prevProj ? prevProj.finance.total : 0;
  const currTotal = currProj ? currProj.finance.total : 0;
  const diff = currTotal - prevTotal;

  let status = '동결';
  if (!prevProj && currProj) status = '신규';
  else if (prevProj && !currProj) status = '일몰';
  else if (diff > 0) status = '증액';
  else if (diff < 0) status = '감액';

  const statusEl = document.getElementById('detail-cmp-status-badge');
  if (statusEl) {
    const clsMap = { '신규': 'badge-purple', '증액': 'badge-blue', '감액': 'badge-red', '동결': 'badge-gray', '일몰': 'badge-amber' };
    statusEl.className = `box-badge ${clsMap[status] || 'badge-gray'}`;
    statusEl.innerText = `${status} (${formatDeltaText(diff, prevTotal)})`;
  }

  document.getElementById('detail-cmp-th-prev').innerText = `${PREV_YEAR}년`;
  document.getElementById('detail-cmp-th-curr').innerText = `${CURR_YEAR}년`;

  const rows = [
    { label: '총 사업비', key: 'total', bold: true },
    { label: '시비 (남양주시)', key: 'city' },
    { label: '도비 (경기도)', key: 'prov' },
    { label: '국비 (정부)', key: 'nat' },
    { label: '기금', key: 'fund' }
  ];

  const tbody = document.getElementById('detail-cmp-finance-tbody');
  if (tbody) {
    tbody.innerHTML = rows.map(r => {
      const pv = prevProj ? prevProj.finance[r.key] : 0;
      const cv = currProj ? currProj.finance[r.key] : 0;
      const d = cv - pv;
      const dCls = d > 0 ? 'delta-up' : d < 0 ? 'delta-down' : 'delta-same';
      const dTxt = d > 0 ? `+${d.toLocaleString()}` : d.toLocaleString();
      const rate = pv > 0 ? `${d > 0 ? '+' : ''}${((d / pv) * 100).toFixed(1)}%` : (cv > 0 ? '신규' : '-');
      const rowBg = r.bold ? 'background:#f8fafc; font-weight:800;' : '';
      return `
        <tr style="${rowBg}">
          <td style="text-align:left; font-weight:${r.bold ? '800' : '600'};">${r.label}</td>
          <td>${pv > 0 ? pv.toLocaleString() : '-'}</td>
          <td style="font-weight:700; color:var(--primary);">${cv > 0 ? cv.toLocaleString() : '-'}</td>
          <td class="${dCls}">${dTxt}</td>
          <td class="${dCls}">${rate}</td>
        </tr>
      `;
    }).join('');
  }

  // 개별 사업 비교 차트
  if (detailCompareChartInst) detailCompareChartInst.destroy();
  const ctx = document.getElementById('detailCompareChart');
  if (ctx) {
    const getVals = p => p ? [p.finance.total, p.finance.city, p.finance.prov, p.finance.nat + p.finance.fund] : [0, 0, 0, 0];
    detailCompareChartInst = new Chart(ctx.getContext('2d'), {
      type: 'bar',
      data: {
        labels: ['총사업비', '시비', '도비', '국비·기금'],
        datasets: [
          { label: `${PREV_YEAR}년`, data: getVals(prevProj), backgroundColor: '#94a3b8', borderRadius: 5 },
          { label: `${CURR_YEAR}년`, data: getVals(currProj), backgroundColor: '#003894', borderRadius: 5 }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          x: { grid: { display: false } },
          y: { ticks: { callback: v => v.toLocaleString() } }
        },
        plugins: {
          legend: { position: 'top', labels: { boxWidth: 12, font: { size: 12, weight: 'bold' } } }
        }
      }
    });
  }

  // 추진계획 좌/우 비교
  const renderPlanCol = (yr, proj, accent) => {
    if (!proj) {
      return `
        <div class="content-box" style="border-top:4px solid #cbd5e1; background:#f8fafc;">
          <div class="box-header"><span class="box-title" style="color:#64748b;">${yr}년 추진계획</span><span class="box-badge badge-gray">미편성</span></div>
          <div class="box-desc" style="color:#94a3b8;">${yr}년에는 해당 사업 데이터가 없습니다.</div>
        </div>
      `;
    }
    return `
      <div class="content-box" style="border-top:4px solid ${accent};">
        <div class="box-header">
          <span class="box-title" style="color:${accent};">📅 ${yr}년 추진계획</span>
          <span class="box-badge badge-blue">${proj.badge}</span>
        </div>
        <div style="display:flex; flex-direction:column; gap:10px;">
          ${proj.plans.map(pl => `
            <div style="background:#f8fafc; border:1px solid var(--border); border-radius:8px; padding:12px;">
              <div style="display:flex; justify-content:space-between; align-items:center; gap:6px; margin-bottom:4px;">
                <b style="color:var(--primary); font-size:0.86rem;">${pl.title}</b>
                <span class="box-badge badge-green">${pl.budget}</span>
              </div>
              <div style="font-size:0.82rem; color:#475569; white-space:pre-line; line-height:1.5;">${pl.desc}</div>
            </div>
          `).join('')}
        </div>
      </div>
    `;
  };

  const cmpPlansEl = document.getElementById('detail-cmp-plans');
  if (cmpPlansEl) {
    cmpPlansEl.innerHTML = renderPlanCol(PREV_YEAR, prevProj, '#64748b') + renderPlanCol(CURR_YEAR, currProj, 'var(--primary)');
  }

  // 신청방법·문의처 및 문서 비교
  const renderMetaCol = (yr, proj, accent) => {
    if (!proj) {
      return `<div class="content-box" style="border-top:4px solid #cbd5e1; background:#f8fafc;"><div class="box-desc" style="color:#94a3b8;">${yr}년 데이터 없음</div></div>`;
    }
    const docLinks = FILE_CATS.map(cat => {
      const fn = proj.docs[cat.key];
      if (!fn) return `<span style="font-size:0.78rem; color:#94a3b8;">${cat.name}: 미등록</span>`;
      return `<button type="button" class="btn-outline btn-xs" style="color:var(--primary); border-color:var(--primary-light);" onclick="window.open('./${encodeURIComponent(fn)}', '_blank')">⬇ ${cat.name}</button>`;
    }).join(' ');

    return `
      <div class="content-box" style="border-top:4px solid ${accent};">
        <div class="box-header"><span class="box-title" style="color:${accent};">📌 ${yr}년 신청·문의 및 문서</span><span class="box-badge badge-gray">${proj.finance.matching}</span></div>
        <div style="font-size:0.84rem; color:#334155; line-height:1.65; margin-bottom:10px;">
          <p><b>지원 대상:</b> ${proj.target}</p>
          <p><b>신청 방법:</b> ${proj.applyInfo}</p>
          <p><b>문의 부서:</b> ${proj.contact}</p>
        </div>
        <div style="display:flex; flex-wrap:wrap; gap:6px; align-items:center; padding-top:8px; border-top:1px solid var(--border);">${docLinks}</div>
      </div>
    `;
  };

  const cmpMetaEl = document.getElementById('detail-cmp-meta');
  if (cmpMetaEl) {
    cmpMetaEl.innerHTML = renderMetaCol(PREV_YEAR, prevProj, '#64748b') + renderMetaCol(CURR_YEAR, currProj, 'var(--accent)');
  }
}

function renderDetailSinglePanel(proj) {
  const setTxt = (id, val) => { const e = document.getElementById(id); if (e) e.innerText = val; };
  const fmt = v => v === 0 ? '-' : v.toLocaleString() + '천원';

  setTxt('fin-total', fmt(proj.finance.total));
  const finCity = document.getElementById('fin-city');
  if (finCity) {
    finCity.innerHTML = proj.finance.fund > 0
      ? `${fmt(proj.finance.city)} <br><span style="font-size:0.74rem; color:#d97706;">(기금: ${fmt(proj.finance.fund)})</span>`
      : fmt(proj.finance.city);
  }
  setTxt('fin-prov', fmt(proj.finance.prov));
  setTxt('fin-nat', fmt(proj.finance.nat));
  setTxt('fin-matching', proj.finance.matching);
  setTxt('fin-exec', proj.finance.agency);

  const planEl = document.getElementById('detail-tab-plan');
  if (planEl) {
    planEl.innerHTML = proj.plans.map(pl => `
      <div class="content-box">
        <div class="box-header">
          <span class="box-title" style="color:var(--primary);">${pl.title}</span>
          <span class="box-badge badge-green">${pl.budget}</span>
        </div>
        <div class="box-desc">${pl.desc}</div>
      </div>
    `).join('');
  }

  const histEl = document.getElementById('detail-history-custom');
  if (histEl) {
    histEl.innerHTML = `
      <div style="background:#f8fafc; border:1px solid #e2e8f0; border-radius:10px; padding:18px; line-height:1.75;">
        <h4 style="font-size:0.96rem; color:var(--primary); margin-bottom:10px; font-weight:800;">📌 신청방법 및 문의처 세부안내</h4>
        <p style="font-size:0.88rem; color:#334155; margin-bottom:6px;"><b>지원 대상:</b> ${proj.target}</p>
        <p style="font-size:0.88rem; color:#334155; margin-bottom:6px;"><b>신청 방법 및 기간:</b> ${proj.applyInfo}</p>
        <p style="font-size:0.88rem; color:#334155;"><b>문의처 및 담당부서:</b> ${proj.contact}</p>
      </div>
    `;
  }

  renderAttachmentRows(proj);
  switchDetailTab('plan');
}

function switchDetailTab(type) {
  const isPlan = (type === 'plan');
  const btnPlan = document.getElementById('tab-btn-plan');
  const btnHist = document.getElementById('tab-btn-history');
  if (btnPlan) btnPlan.classList.toggle('active', isPlan);
  if (btnHist) btnHist.classList.toggle('active', !isPlan);
  document.getElementById('detail-tab-plan').classList.toggle('hidden', !isPlan);
  document.getElementById('detail-tab-history').classList.toggle('hidden', isPlan);
}

const FILE_CATS = [
  { key: 'official', name: '사업관련 공문', badge: 'badge-blue' },
  { key: 'plan', name: '추진계획/계획서', badge: 'badge-green' },
  { key: 'status', name: '추진현황/정산서', badge: 'badge-amber' }
];

function renderAttachmentRows(proj) {
  const cont = document.getElementById('detail-attachments-container');
  if (!cont) return;
  cont.innerHTML = FILE_CATS.map(cat => {
    const filename = proj.docs[cat.key];
    const isRegistered = Boolean(filename && filename.length > 0);
    const safeFilename = encodeURIComponent(filename);
    return `
      <div class="file-manage-row">
        <div>
          <div style="display:flex; align-items:center; gap:8px; margin-bottom:4px;">
            <span class="box-badge ${cat.badge}">${cat.name}</span>
            <span style="font-weight:700; font-size:0.9rem;">문서 연동 상태</span>
          </div>
          <div style="font-size:0.83rem;">
            ${isRegistered
              ? `<span style="color:#047857; font-weight:800; background:#dcfce7; padding:2px 7px; border-radius:6px; margin-right:6px;">✓ 등록됨</span><span>${filename}</span>`
              : `<span style="color:#94a3b8; font-style:italic;">미등록 (data.xlsx에 파일명 입력 필요)</span>`}
          </div>
        </div>
        <button type="button" class="btn-download-file ${isRegistered ? '' : 'disabled'}" ${isRegistered ? `onclick="window.open('./${safeFilename}', '_blank')"` : 'disabled'}>
          ${isRegistered ? '⬇ 서버에서 다운로드' : '다운로드 불가'}
        </button>
      </div>
    `;
  }).join('');
}

// ==========================================================================
// 기업애로사항 접수·관리 (2026v6 양식 + 연도 필터)
// ==========================================================================
function updateGrievanceFilters() {
  const regSelect = document.getElementById('regionFilter');
  if (regSelect) {
    const regions = [...new Set(GRIEVANCE_DATA.map(item => item.region || '기타'))].sort();
    regSelect.innerHTML = '<option value="all">전체 지역 보기</option>' + regions.map(r => `<option value="${r}">${r}</option>`).join('');
  }
  const yrSelect = document.getElementById('grievanceYearFilter');
  if (yrSelect) {
    const years = [...new Set(GRIEVANCE_DATA.map(item => item.year || 2026))].sort((a, b) => b - a);
    yrSelect.innerHTML = '<option value="all">전체 연도</option>' + years.map(y => `<option value="${y}">${y}년</option>`).join('');
  }
}

function renderGrievanceTables(dataList) {
  const tbody = document.getElementById('grievance-tbody');
  const catBox = document.getElementById('category-summary-content');
  const summaryBox = document.getElementById('grievance-summary-content');
  const regionBox = document.getElementById('region-summary-content');
  if (!tbody || !catBox || !summaryBox || !regionBox) return;

  const selectedYear = document.getElementById('grievanceYearFilter')?.value || 'all';
  const searchQuery = (document.getElementById('grievanceSearch')?.value || '').toLowerCase().trim();
  const selectedCat = document.getElementById('grievanceCatFilter')?.value || 'all';
  const selectedStatus = document.getElementById('statusFilter')?.value || 'all';
  const selectedRegion = document.getElementById('regionFilter')?.value || 'all';

  tbody.innerHTML = '';
  if (!dataList || dataList.length === 0) {
    tbody.innerHTML = `<tr><td colspan="8" style="text-align:center; padding:28px; color:#94a3b8;">데이터가 없습니다.</td></tr>`;
    return;
  }

  const activeList = dataList.filter(item => {
    const notDone = !(item.rawStatus || '').toString().includes('완료');
    const matchYr = (selectedYear === 'all' || String(item.year || 2026) === selectedYear);
    return notDone && matchYr;
  });

  const catOrder = ['1. 기업인회 및 경제단체', '2. 개별 기업', '3. 왕숙 도시첨단산단 입주'];
  const catStats = {};
  catOrder.forEach(c => {
    catStats[c] = { total: 0, '진행 중': 0, '검토': 0, '장기검토': 0, '대기': 0, '불가': 0 };
  });

  const statusCounts = { '진행 중': 0, '검토': 0, '장기검토': 0, '대기': 0, '불가': 0 };
  const regionCounts = {};

  activeList.forEach(item => {
    const stKey = normalizeGrievanceStatus(item.rawStatus);
    if (statusCounts[stKey] !== undefined) statusCounts[stKey]++;
    const regKey = item.region || '기타';
    regionCounts[regKey] = (regionCounts[regKey] || 0) + 1;
    const cKey = normalizeGrievanceCategory(item.category);
    if (!catStats[cKey]) catStats[cKey] = { total: 0, '진행 중': 0, '검토': 0, '장기검토': 0, '대기': 0, '불가': 0 };
    catStats[cKey].total++;
    if (catStats[cKey][stKey] !== undefined) catStats[cKey][stKey]++;
  });

  const totalAll = activeList.length;
  const activeAll = statusCounts['진행 중'] + statusCounts['검토'];
  const rateAll = totalAll > 0 ? ((activeAll / totalAll) * 100).toFixed(1) : '0.0';

  let catHtml = `
    <div class="content-box" role="button" tabindex="0" style="padding:14px 16px; border-top:3px solid var(--primary); background:#f8fafc; cursor:pointer;" onclick="document.getElementById('grievanceCatFilter').value='all'; filterGrievanceTable();" onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();document.getElementById('grievanceCatFilter').value='all';filterGrievanceTable();}">
      <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px;">
        <span style="font-size:0.84rem; font-weight:800; color:var(--primary);">전체 합계</span>
        <span class="box-badge badge-blue">추진율 ${rateAll}%</span>
      </div>
      <div style="font-size:1.35rem; font-weight:800; color:var(--text); margin-bottom:6px;">총 ${totalAll}건</div>
      <div style="font-size:0.75rem; color:#475569; line-height:1.5;">
        진행 <b>${statusCounts['진행 중']}</b> · 검토 <b>${statusCounts['검토']}</b> · 장기 <b>${statusCounts['장기검토']}</b> · 대기 <b>${statusCounts['대기']}</b> · 불가 <b>${statusCounts['불가']}</b>
      </div>
    </div>
  `;

  const borderColors = ['#2563eb', '#059669', '#d97706'];
  catOrder.forEach((cName, i) => {
    const st = catStats[cName];
    const activeCnt = st['진행 중'] + st['검토'];
    const rate = st.total > 0 ? ((activeCnt / st.total) * 100).toFixed(1) : '0.0';
    catHtml += `
      <div class="content-box" role="button" tabindex="0" style="padding:14px 16px; border-top:3px solid ${borderColors[i]}; cursor:pointer;" onclick="document.getElementById('grievanceCatFilter').value='${cName}'; filterGrievanceTable();" onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();document.getElementById('grievanceCatFilter').value='${cName}';filterGrievanceTable();}">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px; gap:6px;">
          <span style="font-size:0.83rem; font-weight:700; color:var(--text);">${cName}</span>
          <span class="box-badge badge-green">추진율 ${rate}%</span>
        </div>
        <div style="font-size:1.35rem; font-weight:800; color:${borderColors[i]}; margin-bottom:6px;">${st.total}건</div>
        <div style="font-size:0.75rem; color:#475569; line-height:1.5;">
          진행 <b>${st['진행 중']}</b> · 검토 <b>${st['검토']}</b> · 장기 <b>${st['장기검토']}</b> · 대기 <b>${st['대기']}</b> · 불가 <b>${st['불가']}</b>
        </div>
      </div>
    `;
  });
  catBox.innerHTML = catHtml;

  summaryBox.innerHTML = Object.entries(statusCounts).map(([status, count]) => `
    <div class="content-box" role="button" tabindex="0" style="text-align:center; padding:12px; cursor:pointer;" onclick="document.getElementById('statusFilter').value='${status}'; filterGrievanceTable();" onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();document.getElementById('statusFilter').value='${status}';filterGrievanceTable();}">
      <div style="font-size:0.8rem; font-weight:700; color:var(--text-muted);">${status}</div>
      <div style="font-size:1.3rem; color:var(--primary); font-weight:800;">${count}건</div>
    </div>
  `).join('');

  regionBox.innerHTML = Object.entries(regionCounts).map(([reg, count]) => `
    <div class="content-box" role="button" tabindex="0" style="text-align:center; padding:12px; cursor:pointer; border-top-color:var(--accent);" onclick="document.getElementById('regionFilter').value='${reg}'; filterGrievanceTable();" onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();document.getElementById('regionFilter').value='${reg}';filterGrievanceTable();}">
      <div style="font-size:0.8rem; font-weight:700; color:var(--text-muted);">${reg} 지역</div>
      <div style="font-size:1.3rem; color:var(--accent); font-weight:800;">${count}건</div>
    </div>
  `).join('');

  const filteredData = activeList.filter(item => {
    const stNorm = normalizeGrievanceStatus(item.rawStatus);
    const catNorm = normalizeGrievanceCategory(item.category);
    const matchCat = (selectedCat === 'all' || catNorm === selectedCat);
    const matchStatus = (selectedStatus === 'all' || stNorm === selectedStatus);
    const matchRegion = (selectedRegion === 'all' || item.region === selectedRegion);
    const matchQuery = !searchQuery || [catNorm, item.corpName, item.location, item.region, item.grievanceContent, item.processContent, stNorm]
      .some(v => (v || '').toLowerCase().includes(searchQuery));
    return matchCat && matchStatus && matchRegion && matchQuery;
  });

  if (filteredData.length === 0) {
    tbody.innerHTML = `<tr><td colspan="8" style="text-align:center; padding:26px; color:#94a3b8;">조건에 해당하는 건의사항이 없습니다.</td></tr>`;
  } else {
    tbody.innerHTML = filteredData.map((item, idx) => {
      const stNorm = normalizeGrievanceStatus(item.rawStatus);
      const catNorm = normalizeGrievanceCategory(item.category);
      let badgeStyle = 'background:#fef9c3; color:#a16207;';
      if (stNorm === '진행 중') badgeStyle = 'background:#dcfce7; color:#15803d;';
      else if (stNorm === '불가') badgeStyle = 'background:#fee2e2; color:#dc2626;';
      else if (stNorm === '장기검토') badgeStyle = 'background:#f3e8ff; color:#6d28d9;';
      else if (stNorm === '대기') badgeStyle = 'background:#f1f5f9; color:#475569;';

      let catBadgeClass = 'badge-blue';
      if (catNorm.startsWith('2.')) catBadgeClass = 'badge-green';
      else if (catNorm.startsWith('3.')) catBadgeClass = 'badge-amber';

      return `
        <tr>
          <td style="text-align:center; font-weight:700; color:var(--primary);">${idx + 1}</td>
          <td style="text-align:center; font-weight:700; color:#64748b;">${item.year || 2026}</td>
          <td><span class="box-badge ${catBadgeClass}">${catNorm}</span></td>
          <td><b>${item.corpName}</b></td>
          <td>${item.location} <span style="font-size:0.75rem; color:#64748b;">(${item.region})</span></td>
          <td>${item.grievanceContent}</td>
          <td>${item.processContent}</td>
          <td style="text-align:center;"><span class="box-badge" style="${badgeStyle}">${stNorm}</span></td>
        </tr>
      `;
    }).join('');
  }

  const gCount = document.getElementById('grievance-count');
  if (gCount) {
    gCount.innerText = filteredData.length === activeList.length
      ? `총 접수: ${activeList.length}건`
      : `표시: ${filteredData.length}건 / 전체 ${activeList.length}건`;
  }
}

function filterGrievanceTable() { renderGrievanceTables(GRIEVANCE_DATA); }

function handleExcelUpload(event) {
  const file = event.target.files[0];
  if (!file) return;

  const fileName = file.name.toLowerCase();
  if (!fileName.endsWith('.xlsx') && !fileName.endsWith('.xls') && !fileName.endsWith('.csv')) {
    alert('지원하지 않는 파일 형식입니다.\n엑셀(.xlsx, .xls) 또는 CSV(.csv) 파일로 다시 시도해 주세요.');
    event.target.value = '';
    return;
  }

  const reader = new FileReader();
  reader.onload = function(e) {
    try {
      const workbook = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
      if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
        alert('파일에 읽을 수 있는 시트가 없습니다.\n데이터가 입력된 엑셀 파일인지 확인 후 다시 시도해 주세요.');
        return;
      }

      const hasBiz = workbook.SheetNames.includes('사업현황');
      const parsedGrievances = parseGrievanceWorkbook(workbook);
      const hasIndustry = workbook.SheetNames.some(s => s.startsWith('산업_'));

      if (!hasBiz && parsedGrievances.length === 0 && !hasIndustry) {
        alert('인식 가능한 시트(사업현황, 애로사항, 서식별_원문정리, 또는 산업_요약KPI 등)를 찾지 못했습니다.\ndata.xlsx 또는 기업애로 2026v6 양식 파일인지 확인해 주세요.');
        return;
      }

      if (hasBiz) {
        parseBusinessSheet(workbook);
        populateYearDropdowns();
        renderAllDashboardViews();
      }
      if (parsedGrievances.length > 0) {
        GRIEVANCE_DATA.length = 0;
        GRIEVANCE_DATA.push(...parsedGrievances);
      }
      parseIndustrySheets(workbook);
      updateGrievanceFilters();
      renderGrievanceTables(GRIEVANCE_DATA);
      renderIndustryView();
      alert('업로드된 엑셀 파일로 현황판이 성공적으로 갱신되었습니다.');
    } catch (err) {
      alert('엑셀 파일을 읽는 중 오류가 발생했습니다.\n파일이 손상되었거나 암호가 설정되어 있지 않은지 확인한 뒤 .xlsx 형식으로 다시 저장해 시도해 주세요.');
    }
  };
  reader.readAsArrayBuffer(file);
  event.target.value = '';
}

function clearGrievanceData() {
  const s = document.getElementById('grievanceSearch'); if (s) s.value = '';
  const c = document.getElementById('grievanceCatFilter'); if (c) c.value = 'all';
  const st = document.getElementById('statusFilter'); if (st) st.value = 'all';
  const yr = document.getElementById('grievanceYearFilter'); if (yr) yr.value = 'all';
  fetchExcelData();
  alert('깃허브(서버) data.xlsx 원본 데이터로 복원되었습니다.');
}

// ==========================================================================
// 업무매뉴얼 (e호조 · 보탬e)
// ==========================================================================
function showManual(type) {
  const box = document.getElementById('manual-detail-box');
  if (!box) return;
  box.classList.remove('hidden');
  const isEhojo = (type === 'ehojo');
  document.getElementById('manual-detail-title').innerText = isEhojo
    ? '💰 e호조 회계지출 프로세스 매뉴얼'
    : '📦 보탬e 보조금 교부정산 매뉴얼';
  document.getElementById('manual-detail-desc').innerHTML = isEhojo
    ? '세부사업계획 등록 ➔ 예산과목 배정 ➔ 지출품의 ➔ 지출원인행위 확정 ➔ 지급명령 및 계좌이체'
    : '보조사업 공모 및 신청 접수 ➔ 심의위원회 선정평가 ➔ 보조금 교부결정 통보 ➔ 집행 모니터링 ➔ 실적보고서 검사 및 정산반납 확정';
}

// ==========================================================================
// 산업구조·기업현황 탭 렌더링
// ==========================================================================
function switchIndustryTab(tabName) {
  const tabs = ['timeseries', 'regions', 'comparison', 'policy'];
  tabs.forEach(t => {
    const panel = document.getElementById('ind-tab-' + t);
    const btn = document.getElementById('ind-tab-btn-' + t);
    if (!panel || !btn) return;
    const isActive = (t === tabName);
    panel.classList.toggle('hidden', !isActive);
    btn.classList.toggle('active', isActive);
  });
  if (tabName === 'timeseries') renderIndustryTimeseriesCharts();
  if (tabName === 'regions') renderIndustryRegionChart();
  if (tabName === 'comparison') renderIndustryComparisonCharts();
}

function renderIndustryView() {
  renderIndustryKPI();
  renderIndustryRegionTable();
  renderIndustryCityTable();
  renderIndustryTimeseriesCharts();
  renderIndustryRegionChart();
  renderIndustryComparisonCharts();
}

function renderIndustryKPI() {
  const grid = document.getElementById('industry-kpi-grid');
  if (!grid) return;
  if (!INDUSTRY_DATA.kpi.length) {
    grid.innerHTML = '<div class="content-box" style="grid-column:1/-1; text-align:center; color:#64748b;">data.xlsx에 산업_요약KPI 시트가 없습니다.</div>';
    return;
  }
  const topColors = ['#003894', '#009fe3', '#00a760', '#ef7d00', '#7c3aed', '#dc2626'];
  grid.innerHTML = INDUSTRY_DATA.kpi.map((item, idx) => {
    const numStr = typeof item.value === 'number' ? item.value.toLocaleString() : item.value;
    return `
      <div class="content-box" style="border-top:4px solid ${topColors[idx % topColors.length]}; padding:16px 18px;">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px;">
          <span style="font-size:0.84rem; font-weight:700; color:#475569;">${item.name}</span>
          <span class="box-badge badge-gray">${item.date}</span>
        </div>
        <div style="font-size:1.65rem; font-weight:900; color:var(--text); margin:4px 0 8px;">
          ${numStr}<span style="font-size:0.95rem; font-weight:700; color:#64748b; margin-left:3px;">${item.unit}</span>
        </div>
        <div style="margin-bottom:8px;"><span class="box-badge badge-blue">${item.delta}</span></div>
        <p style="font-size:0.78rem; color:#64748b; line-height:1.45;">${item.desc}</p>
      </div>
    `;
  }).join('');
}

function renderIndustryTimeseriesCharts() {
  const ts = INDUSTRY_DATA.timeseries;
  if (!ts.length) return;
  const isMobile = window.innerWidth < 640;

  if (indCharts.ts) indCharts.ts.destroy();
  const ctx1 = document.getElementById('indTimeseriesChart');
  if (ctx1) {
    indCharts.ts = new Chart(ctx1.getContext('2d'), {
      type: 'line',
      data: {
        labels: ts.map(d => d.period),
        datasets: [
          {
            label: '활동기업 수 (개)',
            data: ts.map(d => d.corps),
            borderColor: '#003894',
            backgroundColor: 'rgba(0, 56, 148, 0.1)',
            borderWidth: 3,
            tension: 0.3,
            yAxisID: 'y'
          },
          {
            label: '종사자 수 (명)',
            data: ts.map(d => d.workers),
            borderColor: '#00a760',
            backgroundColor: 'rgba(0, 167, 96, 0.1)',
            borderWidth: 3,
            tension: 0.3,
            yAxisID: 'y1'
          }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        scales: {
          y: { type: 'linear', position: 'left', title: { display: !isMobile, text: '활동기업 수(개)', font: { weight: 'bold' } } },
          y1: { type: 'linear', position: 'right', grid: { drawOnChartArea: false }, title: { display: !isMobile, text: '종사자 수(명)', font: { weight: 'bold' } } }
        }
      }
    });
  }

  if (indCharts.commute) indCharts.commute.destroy();
  const ctx2 = document.getElementById('indCommuteChart');
  if (ctx2) {
    indCharts.commute = new Chart(ctx2.getContext('2d'), {
      type: 'bar',
      data: {
        labels: ts.map(d => d.period),
        datasets: [
          { label: '남양주 거주 종사자', data: ts.map(d => d.nyjWorkers), backgroundColor: '#003894', borderRadius: 5 },
          { label: '타 시군 거주 종사자', data: ts.map(d => d.otherWorkers), backgroundColor: '#009fe3', borderRadius: 5 },
          {
            label: '타 시군 거주 비중(%)',
            data: ts.map(d => d.otherRatio),
            type: 'line',
            borderColor: '#ef7d00',
            backgroundColor: '#ef7d00',
            borderWidth: 3,
            pointRadius: 5,
            tension: 0.2,
            yAxisID: 'y1'
          }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        scales: {
          y: {
            min: 46000,
            max: 62000,
            title: { display: !isMobile, text: '인원(명)', font: { weight: 'bold' } },
            ticks: { callback: v => v.toLocaleString() }
          },
          y1: {
            position: 'right',
            min: 43.5,
            max: 45.2,
            grid: { drawOnChartArea: false },
            title: { display: !isMobile, text: '비중(%)', font: { weight: 'bold' } },
            ticks: { callback: v => v.toFixed(1) + '%' }
          }
        }
      }
    });
  }
}

function renderIndustryRegionChart() {
  const select = document.getElementById('indRegionMetricSelect');
  const ctx = document.getElementById('indRegionChart');
  if (!select || !ctx || !INDUSTRY_DATA.regions.length) return;

  const metric = select.value;
  const labelMap = {
    '활동기업수': '활동기업 수 (개)',
    '종사자수': '종사자 수 (명)',
    '남양주근무비중': '남양주 근무 비중 (%)',
    '신설집중도': '법인 신설 집중도 (평균=1.0)',
    '공장증감': '등록공장 증감 (개)'
  };

  const sorted = [...INDUSTRY_DATA.regions].sort((a, b) => b[metric] - a[metric]);
  const colors = sorted.map(r => {
    if (metric === '공장증감') return r[metric] >= 0 ? '#003894' : '#ef7d00';
    if (metric === '신설집중도') return r[metric] >= 1.0 ? '#003894' : '#94a3b8';
    return '#009fe3';
  });

  ctx.setAttribute('aria-label', `16개 읍면동별 ${labelMap[metric] || metric} 비교 가로 막대 차트`);
  if (indCharts.region) indCharts.region.destroy();
  indCharts.region = new Chart(ctx.getContext('2d'), {
    type: 'bar',
    data: {
      labels: sorted.map(r => r.name),
      datasets: [{
        label: labelMap[metric] || metric,
        data: sorted.map(r => r[metric]),
        backgroundColor: colors,
        borderRadius: 5
      }]
    },
    options: {
      indexAxis: 'y',
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: {
        x: { grid: { color: 'rgba(0,0,0,0.06)' } },
        y: { grid: { display: false }, ticks: { font: { size: 12, weight: 'bold' } } }
      }
    }
  });
}

function renderIndustryRegionTable() {
  const tbody = document.getElementById('ind-region-tbody');
  if (!tbody || !INDUSTRY_DATA.regions.length) return;
  tbody.innerHTML = INDUSTRY_DATA.regions.map(r => {
    const fColor = r.공장증감 > 0 ? 'color:#003894; font-weight:800;' : r.공장증감 < 0 ? 'color:#dc2626; font-weight:800;' : 'color:#64748b;';
    const eColor = r.종업원증감 > 0 ? 'color:#003894; font-weight:800;' : r.종업원증감 < 0 ? 'color:#dc2626; font-weight:800;' : 'color:#64748b;';
    return `
      <tr>
        <td class="sticky-col" style="text-align:center; font-weight:800; color:var(--text);">${r.name}</td>
        <td>${r.활동기업수.toLocaleString()}</td>
        <td>${r.법인수.toLocaleString()}</td>
        <td>${r.종사자수.toLocaleString()}</td>
        <td>${r.남양주근무비중.toFixed(1)}%</td>
        <td style="${r.신설집중도 >= 1.0 ? 'color:var(--primary); font-weight:700;' : ''}">${r.신설집중도.toFixed(2)}</td>
        <td>${r.공장수.toLocaleString()}</td>
        <td style="${fColor}">${r.공장증감 > 0 ? '+' : ''}${r.공장증감}</td>
        <td style="${eColor}">${r.종업원증감 > 0 ? '+' : ''}${r.종업원증감.toLocaleString()}</td>
      </tr>
    `;
  }).join('');
}

function renderIndustryComparisonCharts() {
  const isMobile = window.innerWidth < 640;
  if (INDUSTRY_DATA.industries.length) {
    if (indCharts.core) indCharts.core.destroy();
    const ctx1 = document.getElementById('indCoreIndustryChart');
    if (ctx1) {
      indCharts.core = new Chart(ctx1.getContext('2d'), {
        type: 'bar',
        data: {
          labels: INDUSTRY_DATA.industries.map(d => d.name),
          datasets: [
            { label: '최근 1년 기업 증감(개)', data: INDUSTRY_DATA.industries.map(d => d.corpDelta), backgroundColor: '#003894', borderRadius: 5 },
            { label: '최근 1년 종사자 증감(명)', data: INDUSTRY_DATA.industries.map(d => d.workerDelta), backgroundColor: '#00a760', borderRadius: 5 }
          ]
        },
        options: { responsive: true, maintainAspectRatio: false }
      });
    }
  }

  if (INDUSTRY_DATA.cities.length) {
    if (indCharts.city) indCharts.city.destroy();
    const ctx2 = document.getElementById('indCityCompChart');
    if (ctx2) {
      indCharts.city = new Chart(ctx2.getContext('2d'), {
        type: 'bar',
        data: {
          labels: INDUSTRY_DATA.cities.map(d => d.name),
          datasets: [
            {
              label: '활동기업 수 (개)',
              data: INDUSTRY_DATA.cities.map(d => d.corps),
              backgroundColor: INDUSTRY_DATA.cities.map(d => d.name === '남양주시' ? '#003894' : '#cbd5e1'),
              borderRadius: 5,
              yAxisID: 'y'
            },
            {
              label: '제조업 비중 (%)',
              data: INDUSTRY_DATA.cities.map(d => d.mfgRatio),
              type: 'line',
              borderColor: '#ef7d00',
              borderWidth: 3,
              yAxisID: 'y1'
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          scales: {
            y: { position: 'left', title: { display: !isMobile, text: '활동기업 수(개)' } },
            y1: { position: 'right', min: 0, max: 35, grid: { drawOnChartArea: false }, title: { display: !isMobile, text: '제조업 비중(%)' } }
          }
        }
      });
    }
  }
}

function renderIndustryCityTable() {
  const tbody = document.getElementById('ind-city-tbody');
  if (!tbody || !INDUSTRY_DATA.cities.length) return;
  tbody.innerHTML = INDUSTRY_DATA.cities.map(c => {
    const isNyj = c.name === '남양주시';
    return `
      <tr style="${isNyj ? 'background:#eff6ff; font-weight:800;' : ''}">
        <td class="sticky-col" style="text-align:center; font-weight:800; ${isNyj ? 'color:var(--primary); background:#eff6ff;' : ''}">${c.name}</td>
        <td>${c.corps.toLocaleString()}</td>
        <td>+${c.growth.toFixed(1)}%</td>
        <td>${c.mfgRatio.toFixed(1)}%</td>
        <td>${c.newRate.toFixed(1)}%</td>
        <td>${c.closeRate.toFixed(1)}%</td>
        <td>${c.avgEmp.toFixed(1)}명</td>
        <td>${c.techCorps.toLocaleString()}</td>
      </tr>
    `;
  }).join('');
}
