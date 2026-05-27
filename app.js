/* ── State ──────────────────────────────────────────── */
let currentFilter = '전체';
let searchQuery   = '';
let isResultsMode = false;

/* ════════════════════════════════════════════════════
   LOCALSTORAGE  수기 입력 데이터 관리
════════════════════════════════════════════════════ */
const EDIT_KEY = 'dept_edit_data_v1';

function loadAllEdit() {
  try { return JSON.parse(localStorage.getItem(EDIT_KEY) || '{}'); }
  catch { return {}; }
}

function getEdit(storeId) {
  const all = loadAllEdit();
  return all[String(storeId)] || { samsungArea:'', lgArea:'', samsungRevenue:'', lgRevenue:'', apple:'', daeco:'' };
}

function persistEdit(storeId, data) {
  const all = loadAllEdit();
  all[String(storeId)] = { ...getEdit(storeId), ...data };
  localStorage.setItem(EDIT_KEY, JSON.stringify(all));
}

/* 저장 버튼 핸들러 */
function saveStoreEdit(storeId) {
  const samsungArea    = (document.getElementById('editSamsungArea')?.value || '').trim();
  const lgArea         = (document.getElementById('editLgArea')?.value || '').trim();
  const samsungRevenue = (document.getElementById('editSamsungRevenue')?.value || '').trim();
  const lgRevenue      = (document.getElementById('editLgRevenue')?.value || '').trim();
  const apple          = document.getElementById('editApple')?.value || '';
  const daeco          = document.getElementById('editDaeco')?.value || '';

  persistEdit(storeId, { samsungArea, lgArea, samsungRevenue, lgRevenue, apple, daeco });

  /* Google Sheets 자동 Push */
  autoSyncToSheets();

  /* "저장 완료" 플래시 */
  const msg = document.getElementById('editSavedMsg');
  if (msg) {
    msg.classList.add('show');
    setTimeout(() => msg.classList.remove('show'), 2200);
  }

  /* 카드 배지 + 도넛 차트 즉시 갱신 */
  renderStores();
  updateHeroChart();
  updateBrandCharts();
}

/* ── Brand → CSS class ─────────────────────────────── */
function brandCls(brand) {
  return { '롯데':'lotte','신세계':'shinsegae','현대':'hyundai','갤러리아':'galleria','AK플라자':'ak' }[brand] || 'ak';
}

/* ── Format helpers ────────────────────────────────── */
function fmtRevenue(v) {
  return v >= 10000 ? (v/10000).toFixed(1)+'조원' : v.toLocaleString()+'억원';
}
function fmtArea(v) { return v ? Number(v).toLocaleString()+' ㎡' : '-'; }

/* ════════════════════════════════════════════════════
   일괄 입력 모달
════════════════════════════════════════════════════ */
function openBulkModal(tab) {
  document.getElementById('bulkOverlay').classList.add('open');
  document.getElementById('bulkModal').classList.add('open');
  document.getElementById('bulkSuccess').style.display = 'none';
  resetDropzone();
  if (tab) switchBulkTab(tab);
}
function closeBulkModal() {
  document.getElementById('bulkOverlay').classList.remove('open');
  document.getElementById('bulkModal').classList.remove('open');
}

/* ── 드래그앤드롭 ──────────────────────────────────── */
function bulkDragOver(e) {
  e.preventDefault();
  document.getElementById('bulkDropzone').classList.add('drag-over');
}
function bulkDragLeave(e) {
  document.getElementById('bulkDropzone').classList.remove('drag-over');
}
function bulkDrop(e) {
  e.preventDefault();
  document.getElementById('bulkDropzone').classList.remove('drag-over');
  const file = e.dataTransfer.files[0];
  if (file) processBulkFile(file);
}
function bulkFileSelected(e) {
  const file = e.target.files[0];
  if (file) processBulkFile(file);
  e.target.value = '';
}
function resetDropzone() {
  const dz = document.getElementById('bulkDropzone');
  dz.innerHTML = `
    <input type="file" id="bulkFileInput" accept=".xlsx,.xls"
           style="display:none" onchange="bulkFileSelected(event)"/>
    <div class="bm-dz-icon">📂</div>
    <div class="bm-dz-text">파일을 드래그하거나 클릭하여 선택</div>
    <div class="bm-dz-hint">.xlsx · .xls</div>`;
}

/* ── 템플릿 다운로드 ───────────────────────────────── */
function downloadTemplate() {
  const header = [
    'ID', '브랜드', '점포명',
    '삼성매출(억원)', '삼성매장위치',
    'LG매출(억원)', 'LG매장위치',
    'Dacor입점(있음/없음)', '애플입점(있음/없음)'
  ];

  const rows = STORES.map(s => {
    const ed = getEdit(s.id);
    return [
      s.id, s.brand, s.name,
      ed.samsungRevenue || '',
      ed.samsungArea    || '',
      ed.lgRevenue      || '',
      ed.lgArea         || '',
      ed.daeco          || '',
      ed.apple          || '',
    ];
  });

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([header, ...rows]);

  /* 컬럼 너비 */
  ws['!cols'] = [
    { wch: 5 }, { wch: 10 }, { wch: 14 },
    { wch: 14 }, { wch: 18 },
    { wch: 12 }, { wch: 18 },
    { wch: 20 }, { wch: 20 },
  ];

  /* 헤더 행 고정 */
  ws['!freeze'] = { xSplit: 0, ySplit: 1 };

  XLSX.utils.book_append_sheet(wb, ws, '입력데이터');

  /* 안내 시트 */
  const guide = [
    ['항목', '입력 방법', '예시'],
    ['삼성매출 / LG매출', '억원 단위 숫자만 입력', '1200'],
    ['삼성매장위치 / LG매장위치', '층·위치 자유 입력', '8F · B1 가전관'],
    ['Dacor입점', '"있음" 또는 "없음" 입력 (빈칸=미입력)', '있음'],
    ['애플입점', '"있음" 또는 "없음" 입력 (빈칸=미입력)', '없음'],
    ['', '', ''],
    ['주의', 'A열(ID)·B열(브랜드)·C열(점포명)은 수정하지 마세요', ''],
  ];
  const wsGuide = XLSX.utils.aoa_to_sheet(guide);
  wsGuide['!cols'] = [{ wch: 22 }, { wch: 38 }, { wch: 18 }];
  XLSX.utils.book_append_sheet(wb, wsGuide, '입력방법');

  XLSX.writeFile(wb, '백화점_수기입력_템플릿.xlsx');
}

/* ── 파일 파싱 & 저장 ──────────────────────────────── */
function normalizeYesNo(val) {
  const v = String(val || '').trim();
  if (/^(있음|y|yes|1|true|o)$/i.test(v)) return '있음';
  if (/^(없음|n|no|0|false|x)$/i.test(v)) return '없음';
  return '';
}

function processBulkFile(file) {
  /* 진행바 표시 */
  const prog = document.getElementById('bulkProgress');
  const bar  = document.getElementById('bulkProgressBar');
  prog.style.display = 'block';
  bar.style.width = '30%';

  const reader = new FileReader();
  reader.onload = function(e) {
    try {
      bar.style.width = '60%';
      const wb   = XLSX.read(e.target.result, { type: 'array' });
      const ws   = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

      if (rows.length < 2) {
        alert('데이터 행이 없습니다. 템플릿을 다시 확인하세요.');
        prog.style.display = 'none'; return;
      }

      const all = loadAllEdit();
      let updated = 0, skipped = 0;

      /* 헤더 스킵, 2행부터 처리 */
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        if (!r || r.length < 1) continue;

        const id = String(r[0]).trim();
        if (!id || !STORES.find(s => String(s.id) === id)) { skipped++; continue; }

        const samsungRevenue = String(r[3] || '').trim();
        const samsungArea    = String(r[4] || '').trim();
        const lgRevenue      = String(r[5] || '').trim();
        const lgArea         = String(r[6] || '').trim();
        const daeco          = normalizeYesNo(r[7]);
        const apple          = normalizeYesNo(r[8]);

        /* 숫자 유효성 */
        const srNum = samsungRevenue === '' ? '' : (isNaN(Number(samsungRevenue)) ? (all[id]?.samsungRevenue || '') : samsungRevenue);
        const lrNum = lgRevenue      === '' ? '' : (isNaN(Number(lgRevenue))      ? (all[id]?.lgRevenue      || '') : lgRevenue);

        all[id] = {
          ...getEdit(id),
          samsungRevenue: srNum,
          samsungArea,
          lgRevenue: lrNum,
          lgArea,
          daeco,
          apple,
        };
        updated++;
      }

      bar.style.width = '100%';
      localStorage.setItem(EDIT_KEY, JSON.stringify(all));

      setTimeout(() => {
        prog.style.display = 'none';
        bar.style.width = '0%';

        /* 성공 메시지 */
        const successEl = document.getElementById('bulkSuccess');
        document.getElementById('bulkSuccessMsg').textContent =
          `${updated}개 점포 데이터 저장 완료${skipped ? ` (${skipped}행 무시됨)` : ''}`;
        successEl.style.display = 'flex';

        /* 차트·카드 갱신 */
        renderStores();
        updateHeroChart();
        updateBrandCharts();

        /* Google Sheets 자동 Push */
        autoSyncToSheets();
      }, 400);

    } catch(err) {
      prog.style.display = 'none';
      alert('파일 읽기 오류: ' + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

/* ── Hero Donut Chart ──────────────────────────────── */
function updateHeroChart() {
  const all = loadAllEdit();
  let sr = 0, lr = 0;
  Object.values(all).forEach(ed => {
    sr += Number(ed.samsungRevenue) || 0;
    lr += Number(ed.lgRevenue)      || 0;
  });

  const R = 28, C = 2 * Math.PI * R;   // 원 둘레 ≈ 175.93
  const total = sr + lr;

  const sSeg = document.getElementById('donutSamsung');
  const lSeg = document.getElementById('donutLg');
  const sSum = document.getElementById('heroSamsungSum');
  const lSum = document.getElementById('heroLgSum');
  const cEl  = document.getElementById('heroChartCompete');
  const box  = document.getElementById('heroDonutBox');

  if (!sSeg || !lSeg) return;

  if (total === 0) {
    // 데이터 없음 — 트랙만 표시
    sSeg.setAttribute('stroke-dasharray', `0 ${C}`);
    lSeg.setAttribute('stroke-dasharray', `0 ${C}`);
    if (sSum) sSum.textContent = '-';
    if (lSum) lSum.textContent = '-';
    if (cEl)  { cEl.textContent = '--%'; cEl.className = 'hcc-val'; }
    if (box)  box.classList.add('no-data');
    return;
  }

  if (box) box.classList.remove('no-data');

  // 세그먼트 길이 계산 (12시 방향 시작)
  const sLen  = (sr / total) * C;
  const lLen  = (lr / total) * C;
  const start = -(C / 4);   // 12시 방향 오프셋

  sSeg.setAttribute('stroke-dasharray',  `${sLen.toFixed(2)} ${(C - sLen).toFixed(2)}`);
  sSeg.setAttribute('stroke-dashoffset', start.toFixed(2));

  lSeg.setAttribute('stroke-dasharray',  `${lLen.toFixed(2)} ${(C - lLen).toFixed(2)}`);
  lSeg.setAttribute('stroke-dashoffset', (start - sLen).toFixed(2));

  // 금액 표시
  const fmt = v => v >= 10000 ? (v/10000).toFixed(1)+'조' : v.toLocaleString()+'억';
  if (sSum) sSum.textContent = fmt(sr);
  if (lSum) lSum.textContent = fmt(lr);

  // 경쟁력 %
  if (cEl) {
    if (lr > 0) {
      const ratio = Math.round(sr / lr * 100);
      cEl.textContent = ratio + '%';
      cEl.className   = 'hcc-val ' + (ratio >= 100 ? 'hcc-up' : 'hcc-dn');
    } else {
      cEl.textContent = '삼성 100%+';
      cEl.className   = 'hcc-val hcc-up';
    }
  }
}

/* ── Brand Mini Donut Charts ───────────────────────── */
function updateBrandCharts() {
  const all = loadAllEdit();
  const brands = [
    { brand: '롯데',     key: 'lotte'     },
    { brand: '신세계',   key: 'shinsegae' },
    { brand: '현대',     key: 'hyundai'   },
    { brand: '갤러리아', key: 'galleria'  },
    { brand: 'AK플라자', key: 'ak'        },
  ];

  brands.forEach(({ brand, key }) => {
    const storeIds = STORES.filter(s => s.brand === brand).map(s => String(s.id));

    let sr = 0, lr = 0;
    storeIds.forEach(id => {
      const ed = all[id] || {};
      sr += Number(ed.samsungRevenue) || 0;
      lr += Number(ed.lgRevenue)      || 0;
    });

    const R = 16, C = 2 * Math.PI * R;   // ≈ 100.53
    const total = sr + lr;

    const sSeg = document.getElementById(`mdSamsung_${key}`);
    const lSeg = document.getElementById(`mdLg_${key}`);
    const cEl  = document.getElementById(`mdCompete_${key}`);
    if (!sSeg || !lSeg) return;

    if (total === 0) {
      sSeg.setAttribute('stroke-dasharray', `0 ${C}`);
      lSeg.setAttribute('stroke-dasharray', `0 ${C}`);
      if (cEl) { cEl.textContent = '--%'; cEl.className = 'hcc-val'; }
      return;
    }

    const sLen  = (sr / total) * C;
    const lLen  = (lr / total) * C;
    const start = -(C / 4);

    sSeg.setAttribute('stroke-dasharray',  `${sLen.toFixed(2)} ${(C - sLen).toFixed(2)}`);
    sSeg.setAttribute('stroke-dashoffset', start.toFixed(2));
    lSeg.setAttribute('stroke-dasharray',  `${lLen.toFixed(2)} ${(C - lLen).toFixed(2)}`);
    lSeg.setAttribute('stroke-dashoffset', (start - sLen).toFixed(2));

    if (cEl) {
      if (lr > 0) {
        const ratio = Math.round(sr / lr * 100);
        cEl.textContent = ratio + '%';
        cEl.className   = 'hcc-val ' + (ratio >= 100 ? 'hcc-up' : 'hcc-dn');
      } else {
        cEl.textContent = sr > 0 ? '↑↑' : '--%';
        cEl.className   = 'hcc-val ' + (sr > 0 ? 'hcc-up' : '');
      }
    }
  });
}

/* ── Clock ─────────────────────────────────────────── */
function tick() {
  const now = new Date();
  const pad = n => String(n).padStart(2,'0');
  const t = `${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`;
  ['heroClock','compClock'].forEach(id => {
    const el = document.getElementById(id); if (el) el.textContent = t;
  });
}

/* ════════════════════════════════════════════════════
   MODE SWITCHING
════════════════════════════════════════════════════ */
function activateResults(keepQuery) {
  isResultsMode = true;
  document.getElementById('app').className = 'results-mode';
  const heroVal = document.getElementById('heroInp').value;
  document.getElementById('compInp').value = heroVal;
  document.getElementById('compClr').classList.toggle('on', heroVal.length > 0);
  renderStores();
}

function backToHero() {
  isResultsMode = false;
  document.getElementById('app').className = 'hero-mode';
  currentFilter = '전체';
  searchQuery   = '';
  document.getElementById('heroInp').value = '';
  document.getElementById('compInp').value = '';
  document.getElementById('heroClr').classList.remove('on');
  document.getElementById('compClr').classList.remove('on');
  document.querySelectorAll('.chip').forEach(c => c.classList.toggle('active', c.dataset.filter === '전체'));
  document.querySelectorAll('.ctab').forEach(c => c.classList.toggle('active', c.dataset.filter === '전체'));
}

/* ════════════════════════════════════════════════════
   HERO INPUT HANDLERS
════════════════════════════════════════════════════ */
function heroClr() {
  document.getElementById('heroInp').value = '';
  document.getElementById('heroClr').classList.remove('on');
  searchQuery = '';
  if (isResultsMode) {
    document.getElementById('compInp').value = '';
    document.getElementById('compClr').classList.remove('on');
    renderStores();
  }
}

function heroFilter(btn) {
  document.querySelectorAll('.chip').forEach(c => c.classList.remove('active'));
  btn.classList.add('active');
  const f = btn.dataset.filter;
  document.querySelectorAll('.ctab').forEach(c => c.classList.toggle('active', c.dataset.filter === f));
  currentFilter = f;
  activateResults(true);
}

/* ════════════════════════════════════════════════════
   RESULTS INPUT HANDLERS
════════════════════════════════════════════════════ */
function setFilter(btn) {
  document.querySelectorAll('.ctab').forEach(c => c.classList.remove('active'));
  btn.classList.add('active');
  const f = btn.dataset.filter;
  document.querySelectorAll('.chip').forEach(c => c.classList.toggle('active', c.dataset.filter === f));
  currentFilter = f;
  renderStores();
}

function handleCompSearch(e) {
  searchQuery = e.target.value.trim();
  document.getElementById('compClr').classList.toggle('on', searchQuery.length > 0);
  renderStores();
}

function clearComp() {
  document.getElementById('compInp').value = '';
  document.getElementById('compClr').classList.remove('on');
  searchQuery = '';
  renderStores();
}

/* ════════════════════════════════════════════════════
   RENDER STORES  (카드 그리드)
════════════════════════════════════════════════════ */
function xbadgeHtml(ed) {
  const parts = [];
  if (ed.apple === '있음') parts.push('<span class="xbadge xbadge-apple">🍎 Apple</span>');
  if (ed.apple === '없음') parts.push('<span class="xbadge xbadge-none">🍎 Apple ✕</span>');
  if (ed.daeco === '있음') parts.push('<span class="xbadge xbadge-daeco">Dacor</span>');
  if (ed.daeco === '없음') parts.push('<span class="xbadge xbadge-none">Dacor ✕</span>');
  const sr = Number(ed.samsungRevenue) || 0;
  const lr = Number(ed.lgRevenue) || 0;
  if (sr > 0 && lr > 0) {
    const ratio = Math.round(sr / lr * 100);
    const cls   = ratio >= 100 ? 'xbadge-compete-up' : 'xbadge-compete-dn';
    parts.push(`<span class="xbadge ${cls}">⚡ ${ratio}%</span>`);
  }
  return parts.length ? `<div class="card-xbadges">${parts.join('')}</div>` : '';
}

function renderStores() {
  let list = STORES;
  if (currentFilter !== '전체') list = list.filter(s => s.brand === currentFilter);
  if (searchQuery) {
    const q = searchQuery.toLowerCase();
    list = list.filter(s =>
      (s.brand + s.name).toLowerCase().includes(q) ||
      s.city.toLowerCase().includes(q) ||
      s.address.toLowerCase().includes(q)
    );
  }

  const grid  = document.getElementById('storesGrid');
  const empty = document.getElementById('emptyState');
  const cnt   = document.getElementById('resultCount');
  if (cnt) cnt.textContent = list.length + '개 점포';

  if (!list.length) {
    grid.style.display = 'none';
    empty.style.display = 'flex';
    return;
  }
  grid.style.display = 'grid';
  empty.style.display = 'none';

  grid.innerHTML = list.map((s, i) => {
    const bc  = brandCls(s.brand);
    const ed  = getEdit(s.id);
    return `
<div class="store-card" onclick="openDetail(${s.id})"
     style="animation-delay:${Math.min(i,20)*0.03}s">
  <div class="card-bar bar-${bc}"></div>
  <div class="card-body">
    <span class="card-badge br-${bc}">${s.brand}</span>
    <div class="card-name">${s.brand}백화점 ${s.name}</div>
    <div class="card-district">📍 ${s.city}</div>
    ${s.tradeArea ? `<div class="card-trade-area">🏙 ${s.tradeArea}</div>` : ''}
    <div class="card-features">${(s.features||[]).map(f=>`<span class="card-feat">${f}</span>`).join('')}</div>
    <div class="card-metrics">
      <div class="card-metric">
        <div class="metric-lbl">매출액(추정)</div>
        <div class="metric-val">${fmtRevenue(s.revenue)}</div>
      </div>
      <div class="card-metric">
        <div class="metric-lbl">입점 브랜드</div>
        <div class="metric-val">${s.brandCount.toLocaleString()}개</div>
      </div>
      <div class="card-metric">
        <div class="metric-lbl">영업면적</div>
        <div class="metric-val">${fmtArea(s.operatingArea)}</div>
      </div>
      <div class="card-metric">
        <div class="metric-lbl">개점연도</div>
        <div class="metric-val">${s.openYear}년</div>
      </div>
    </div>
    ${xbadgeHtml(ed)}
  </div>
  <div class="card-cta">▶ 상세 정보 보기</div>
</div>`;
  }).join('');
}

/* ════════════════════════════════════════════════════
   DETAIL PANEL
════════════════════════════════════════════════════ */
const DESC = {
  1:  '1979년 개점 이후 국내 대형 백화점 시대를 연 롯데의 플래그십. 명동 중심부에 위치하며 해외 관광객을 포함한 연간 방문객 3,000만 명 이상을 집객하는 국내 유통의 상징적 거점.',
  2:  '롯데월드몰·아이스링크·아쿠아리움과 함께 잠실 복합 문화단지를 구성. 영업면적 65,000㎡로 롯데 최대 규모를 자랑하며 잠실 MICE 지구의 핵심 유통 인프라.',
  3:  '대치동 학원가와 강남 오피스 밀집 상권을 배후로 두며, 리뉴얼로 MD 고급화에 성공한 롯데 강남권 전략 점포.',
  4:  '서울 동북권 노원·도봉·강북 3개구를 아우르는 광역 집객 거점. 노원역 인접으로 교통 편의성이 뛰어나며 중산층 가족 고객이 핵심.',
  5:  '영등포역 직결 입지와 타임스퀘어 인접 시너지로 서울 서남권 직장인·주거 고객을 흡수하는 롯데 서울 서남권 핵심 점포.',
  6:  '인천 구월동 신도심의 유통 랜드마크. 경인선 접근성과 인천 남동구 아파트 밀집 배후 수요를 기반으로 안정적 매출 구조를 유지.',
  7:  '수원역 일대 팔달구 상권의 핵심. 경기 남부 광역 집객이 가능하며 수원 시민의 대표 쇼핑 공간으로 자리 잡은 롯데 경기남부 거점.',
  8:  '안양·의왕·군포 광역 배후 수요를 기반으로 한 평촌 신도시 대표 백화점. 롯데 경기 중부권 안정적 수익 점포.',
  9:  '2021년 동탄2신도시 개점과 함께 경기 남동부 신흥 유통 거점으로 급부상. 젊은 신혼부부·IT 직장인을 겨냥한 최신 MD 구성.',
  10: '롯데타운 복합단지(롯데호텔·롯데마트·롯데시네마 포함) 앵커 스토어. 부산 서면 상권의 중심이자 부산 서부권 최대 집객 시설.',
  11: '부산 관광 허브 광복동에 위치한 롯데 최대 규모 점포. 연간 수백만 명의 외국인 관광객이 방문하는 부산 랜드마크 유통 시설.',
  12: '동부산 프리미엄 아울렛·기장 해수욕장 인근 복합 관광 상권. 동부산 테마파크 단지와 연계한 레저·쇼핑 융합 점포.',
  13: '대구 중구 동성로·반월당 상권 중심부에 위치한 롯데 대경권 거점. 대구 도심 최대 유통 밀집 상권의 핵심 앵커.',
  14: '1930년 개점한 국내 현존 최고(最古) 백화점. 소공동 구 조선호텔 부지에 위치하며 역사·건축적 가치를 보유한 신세계 플래그십.',
  15: '국내 단일 점포 매출 1위(연 2조 7,000억원). 2006년 대규모 리뉴얼 이후 럭셔리 포지셔닝을 극대화하여 에르메스·샤넬·루이비통 등 3대 명품 최고 매출 기록.',
  16: '타임스퀘어 복합몰 내 신세계 입점으로 영등포 상권 프리미엄화를 주도. 영등포역 직결로 서남권 직장인·주거 고객을 흡수.',
  17: '스타필드 하남 앵커 스토어로 수도권 동남부 최대 쇼핑 복합단지를 형성. 하남·미사·위례 신도시 중산층 고객 집중.',
  18: '동대구역 복합환승센터와 직결되는 대경권 최대·최고급 백화점. 293,000㎡ 초대형 규모로 대구·경북 럭셔리 소비를 집약.',
  19: '2009~2016년 기네스 세계 최대 백화점 기록 보유. 293,000㎡에 아이스링크·스파·골프레인지를 포함한 복합 문화 공간으로 부산 해운대 최고 관광 명소.',
  20: '광주 상무지구 신도심의 유일한 신세계. 호남권 최고급 소비 패턴을 보유한 광주 VIP 고객의 핵심 쇼핑 공간.',
  21: '천안·아산 광역 배후 수요와 수도권 접근성을 결합한 충청권 신세계 거점.',
  22: '1985년 개점 이후 압구정 로데오 상권의 형성에 기여한 현대백화점 원조 플래그십. 40년 전통의 강남 럭셔리 고정 고객을 보유.',
  23: 'COEX 컨벤션센터 연계로 국제 비즈니스·전시회 방문객을 흡수하는 특수 상권. 외국인 출장객 및 테헤란밸리 직장인이 핵심 고객.',
  24: '목동 신시가지 교육·주거 상권의 중심. 안정적인 중산층 가족 고객과 고소득 전문직이 주 고객층.',
  25: '신촌·홍대 대학가 인근 현대 U-PLEX로 2030 젊은 고객층이 주 타깃. 서울 북서권 문화·소비 허브.',
  26: '서울 강동구 천호역 직결 입지. 강동·하남 광역 배후 수요를 기반으로 한 안정적 매출 구조.',
  27: '신도림 디큐브시티 복합몰 내 입점으로 신도림역 초역세권 접근성 보유. 구로·영등포 직장인 핵심 고객.',
  28: '2021년 개점 즉시 MZ세대 성지로 급부상. 실내 정원·인공폭포·5층 천장 등 혁신 공간 설계로 주말 10만 명 방문.',
  29: '판교 테크노밸리 IT 고소득 직장인이 핵심 고객. 235,000㎡ 초대형 규모에 아트리움 광장·문화 행사로 수도권 동남부 최고 집객 명소.',
  30: '부천 중동 신도시 핵심 상권. 인천·부천·서울 서부권을 아우르는 광역 집객 배후 수요를 보유.',
  31: '대구 달서구 성서·죽전 신흥 주거 상권의 핵심. 대구 서부권 최대 백화점.',
  32: '부산역·부산항 인접한 부산 도심 동구 상권. 부산 북부권·경남 광역에서의 접근성이 탁월.',
  33: '국내 최고급 럭셔리 백화점. EAST·WEST 두 동으로 운영되며 에르메스·샤넬·루이비통 전국 매출 1위를 기록. 야간 LED 파사드는 압구정 관광 명소.',
  34: '대전 서구 둔산 신도심의 최고급 랜드마크 백화점. 대전·세종·충청권 VIP 고객 충성도가 높다.',
  35: '광교 신도시 호수공원 프리미엄 입지에 2020년 개점. 수원·광교 고소득 거주자를 핵심 고객으로 한 갤러리아 수도권 신규 플래그십.',
  36: '천안 서북구 상권의 갤러리아 충청권 거점. 천안·아산 광역 배후 수요와 수도권 접근성 결합.',
  37: '진주·경남 서부권 유일한 백화점. 지역 내 독보적 포지션으로 경남 서부 중산층 소비를 흡수.',
  38: '수원역 환승센터와 직결되는 최고 접근성의 AK플라자 수원 대표 점포. 경기 남부 광역 집객.',
  39: '분당 야탑역 인근 AK플라자 분당 거점. 분당 신도시 중산층 가족 고객을 중심으로 30년 이상 안정적 영업.',
  40: '홍대·합정 상권에 위치한 AK플라자 서울 점포. MZ세대 문화 소비 트렌드를 반영한 젊은 MD 구성.',
  41: '강원 원주시 도심의 유일한 백화점. 원주 혁신도시 성장과 함께 강원 남부권 집객 거점으로 성장 중.',
  42: '1999년 일산 신도시 최초 대형 백화점으로 고양시 서부권 유통의 중심 역할. 킨텍스 국제전시장과 일산호수공원을 배후로 두며 고양·파주 광역 수요를 흡수.',
  43: '청량리역 민자역사에 입점, KTX·수도권 전철 7개 노선이 교차하는 서울 동북부 최대 교통 허브의 유통 거점. 동대문·성동·중랑구 광역 수요를 집약.',
  44: '구리·남양주 80만 배후 인구를 기반으로 한 경기 동북부 롯데 거점. 스타필드 하남·별내선 개통 등 경쟁 환경 변화 속에서도 안정적 생활 상권 유지.',
  45: '광주 전통 도심 금남로·충장로 상권에 위치한 롯데 호남권 거점. 도시철도 직근 접근성과 대규모 리뉴얼로 신세계 광주점과 경쟁하며 호남 유통 주도권 다툼.',
  46: '전북 유일의 대형 백화점으로 전주·익산·군산 등 전라북도 전역의 소비를 집약. 2025년 대규모 리뉴얼을 통해 프리미엄 MD 강화 및 집객력 제고 추진.',
  47: '울산 삼산동 최고 상권에서 현대백화점 울산점과 맞대면 경쟁 중인 롯데 울산 전략 점포. 현대자동차·현대중공업 임직원 집중 배후를 공유하며 명품 MD 확장.',
  48: '창원 상남동 최대 번화가를 배후로 경남 서부권 최고급 소비를 집약하는 롯데 경남 핵심 거점. 창원시 통합(2010년) 이후 마산·진해 광역 수요까지 흡수하며 성장.',
  49: '서울 성북구 미아사거리역 직결 입지의 현대백화점 서울 북부 전략 점포. 성북·강북·도봉구 중산층 가족 고객을 핵심 타깃으로 안정적 매출 기반을 유지.',
};

function selOpt(val, opt) {
  return val === opt ? 'selected' : '';
}

function openDetail(id) {
  const s  = STORES.find(x => x.id === id);
  if (!s) return;
  const bc = brandCls(s.brand);
  const ed = getEdit(s.id);

  /* 삼성·LG 면적 pill */
  const sAreaPill = ed.samsungArea
    ? `<span class="dp-area-pill">면적 ${Number(ed.samsungArea).toLocaleString()} ㎡</span>` : '';
  const lAreaPill = ed.lgArea
    ? `<span class="dp-area-pill">면적 ${Number(ed.lgArea).toLocaleString()} ㎡</span>` : '';
  const sRevPill = ed.samsungRevenue
    ? `<span class="dp-area-pill dp-rev-pill">매출 ${Number(ed.samsungRevenue).toLocaleString()} 억</span>` : '';
  const lRevPill = ed.lgRevenue
    ? `<span class="dp-area-pill dp-rev-pill">매출 ${Number(ed.lgRevenue).toLocaleString()} 억</span>` : '';

  /* 삼성 vs LG 경쟁력 자동 계산 */
  const sr = Number(ed.samsungRevenue) || 0;
  const lr = Number(ed.lgRevenue) || 0;
  const total = sr + lr;
  const competeSectionHtml = (sr > 0 && lr > 0) ? (() => {
    const ratio = Math.round(sr / lr * 100);
    const cls   = ratio >= 100 ? 'compete-up' : 'compete-dn';
    return `
<div class="dp-section dp-compete-inline">
  <span class="dp-label" style="margin:0">경쟁력</span>
  <span class="compete-inline-val ${cls}"><strong>${ratio}%</strong></span>
  <span class="compete-inline-note">(삼성 ${sr.toLocaleString()}억 ÷ LG ${lr.toLocaleString()}억)</span>
</div>`;
  })() : '';

  document.getElementById('detailContent').innerHTML = `
<div class="dp-head">
  <button class="dp-close" onclick="closeDetail()">✕</button>
  <span class="dp-brand-badge br-${bc}">${s.brand}백화점</span>
  <div class="dp-store-name">${s.brand}백화점 ${s.name}</div>
  <div class="dp-city">📍 ${s.city}</div>
  ${s.notes ? `<span class="dp-note">★ ${s.notes}</span>` : ''}
</div>

<div class="dp-section">
  <div class="dp-label">핵심 지표</div>
  <div class="dp-grid2">
    <div class="dp-metric">
      <div class="dp-metric-lbl">📅 개점일</div>
      <div class="dp-metric-val">${s.openDate}</div>
    </div>
    <div class="dp-metric gold">
      <div class="dp-metric-lbl">💰 2025년 매출(추정)</div>
      <div class="dp-metric-val">${fmtRevenue(s.revenue)}</div>
    </div>
    <div class="dp-metric">
      <div class="dp-metric-lbl">📐 영업면적</div>
      <div class="dp-metric-val">${fmtArea(s.operatingArea)}</div>
    </div>
    <div class="dp-metric">
      <div class="dp-metric-lbl">📦 연면적</div>
      <div class="dp-metric-val">${fmtArea(s.totalArea)}</div>
    </div>
    <div class="dp-metric">
      <div class="dp-metric-lbl">🏪 입점 브랜드</div>
      <div class="dp-metric-val">${s.brandCount.toLocaleString()} 개</div>
    </div>
    <div class="dp-metric">
      <div class="dp-metric-lbl">👥 임직원</div>
      <div class="dp-metric-val">${s.employees.toLocaleString()} 명</div>
    </div>
  </div>
</div>

${s.tradeArea ? `
<div class="dp-section">
  <div class="dp-label">상권 현황</div>
  <div class="dp-trade-area">🏙 ${s.tradeArea}</div>
</div>` : ''}

${s.features && s.features.length ? `
<div class="dp-section">
  <div class="dp-label">백화점 특징</div>
  <div class="dp-features">${s.features.map(f=>`<span class="dp-feat">${f}</span>`).join('')}</div>
</div>` : ''}

<div class="dp-section">
  <div class="dp-label">주소</div>
  <div class="dp-addr-box">
    <span class="dp-addr-ico">🗺️</span>
    <div class="dp-addr-text">${s.address}</div>
  </div>
</div>

<div class="dp-section">
  <div class="dp-label">삼성 · LG 매장 위치</div>
  <div class="dp-brand-row dp-samsung-row">
    <span class="dp-brand-tag dp-samsung-tag">SAMSUNG</span>
    <div>
      <div class="dp-brand-loc">${s.samsung}</div>
      <div class="dp-pill-row">${sAreaPill}${sRevPill}</div>
    </div>
  </div>
  <div class="dp-brand-row dp-lg-row">
    <span class="dp-brand-tag dp-lg-tag">LG</span>
    <div>
      <div class="dp-brand-loc">${s.lg}</div>
      <div class="dp-pill-row">${lAreaPill}${lRevPill}</div>
    </div>
  </div>
  ${ed.daeco === '있음' ? `
  <div class="dp-brand-row dp-dacor-row">
    <span class="dp-brand-tag dp-dacor-tag">Dacor</span>
    <div>
      <div class="dp-brand-loc">입점 확인</div>
    </div>
  </div>` : ''}
</div>

<div class="dp-section">
  <div class="dp-label">점포 소개</div>
  <div class="dp-desc">${DESC[s.id] || ''}</div>
</div>

<div class="dp-section">
  <div class="dp-label">주요 특징</div>
  <div class="dp-tags">${s.highlights.map(h=>`<span class="dp-tag">${h}</span>`).join('')}</div>
</div>

<!-- ── 수기 입력 섹션 ─────────────────────────────── -->
<div class="dp-section dp-edit-section">
  <div class="edit-section-head">
    <div class="dp-label" style="margin:0">추가 정보</div>
    <span class="edit-tag">수기 입력</span>
  </div>

  <div class="edit-grid">
    <!-- 삼성 매장 면적 -->
    <div class="edit-field">
      <div class="edit-field-lbl">
        <span class="efl-ico" style="color:#8aabff">▣</span> 삼성 매장 면적
      </div>
      <div class="edit-num-wrap">
        <input id="editSamsungArea" type="number" class="edit-inp"
               value="${ed.samsungArea}" placeholder="예: 500" min="0" />
        <span class="edit-unit">㎡</span>
      </div>
    </div>

    <!-- LG 매장 면적 -->
    <div class="edit-field">
      <div class="edit-field-lbl">
        <span class="efl-ico" style="color:#ff9aaf">▣</span> LG 매장 면적
      </div>
      <div class="edit-num-wrap">
        <input id="editLgArea" type="number" class="edit-inp"
               value="${ed.lgArea}" placeholder="예: 450" min="0" />
        <span class="edit-unit">㎡</span>
      </div>
    </div>

    <!-- 삼성 매출 -->
    <div class="edit-field">
      <div class="edit-field-lbl">
        <span class="efl-ico" style="color:#8aabff">💰</span> 삼성 매출
      </div>
      <div class="edit-num-wrap">
        <input id="editSamsungRevenue" type="number" class="edit-inp"
               value="${ed.samsungRevenue}" placeholder="예: 120" min="0" />
        <span class="edit-unit">억</span>
      </div>
    </div>

    <!-- LG 매출 -->
    <div class="edit-field">
      <div class="edit-field-lbl">
        <span class="efl-ico" style="color:#ff9aaf">💰</span> LG 매출
      </div>
      <div class="edit-num-wrap">
        <input id="editLgRevenue" type="number" class="edit-inp"
               value="${ed.lgRevenue}" placeholder="예: 90" min="0" />
        <span class="edit-unit">억</span>
      </div>
    </div>

    <!-- 애플 입점 여부 -->
    <div class="edit-field">
      <div class="edit-field-lbl">
        <span class="efl-ico">🍎</span> 애플 입점 여부
      </div>
      <select id="editApple" class="edit-sel">
        <option value="" ${selOpt(ed.apple,'')}>미확인</option>
        <option value="있음" ${selOpt(ed.apple,'있음')}>있음</option>
        <option value="없음" ${selOpt(ed.apple,'없음')}>없음</option>
      </select>
    </div>

    <!-- Dacor 입점 여부 -->
    <div class="edit-field">
      <div class="edit-field-lbl">
        <span class="efl-ico" style="color:#90c8ff">D</span> Dacor 입점 여부
      </div>
      <select id="editDaeco" class="edit-sel">
        <option value="" ${selOpt(ed.daeco,'')}>미확인</option>
        <option value="있음" ${selOpt(ed.daeco,'있음')}>있음</option>
        <option value="없음" ${selOpt(ed.daeco,'없음')}>없음</option>
      </select>
    </div>

  </div>

  <div class="edit-footer">
    <span class="edit-saved-msg" id="editSavedMsg">✓ 저장 완료</span>
    <button class="edit-save-btn" onclick="saveStoreEdit(${s.id})">💾 저장</button>
  </div>
</div>

${competeSectionHtml}

<!-- ── 공유 섹션 ─────────────────────────────── -->
<div class="dp-section dp-share-section">
  <div class="dp-label">공유 링크</div>
  <p class="dp-share-desc">수기 입력 데이터를 URL에 담아 공유합니다. 링크를 받은 사람은 같은 데이터를 볼 수 있습니다.</p>
  <button class="share-btn" onclick="copyShareLink()">🔗 공유 링크 복사</button>
  <span class="share-copied" id="shareCopied">✓ 복사됨!</span>
</div>`;

  document.getElementById('overlay').classList.add('on');
  setTimeout(() => document.getElementById('detailPanel').classList.add('open'), 10);
  document.getElementById('detailPanel').scrollTop = 0;
}

function closeDetail() {
  document.getElementById('detailPanel').classList.remove('open');
  document.getElementById('overlay').classList.remove('on');
}


/* ── 탭 전환 ────────────────────────────────────────── */
function switchBulkTab(tab) {
  ['excel','json','sheets'].forEach(t => {
    document.getElementById('bulkPanel' + t.charAt(0).toUpperCase() + t.slice(1)).style.display = t === tab ? '' : 'none';
    document.getElementById('tab' + t.charAt(0).toUpperCase() + t.slice(1)).classList.toggle('active', t === tab);
  });
  document.getElementById('bulkSuccess').style.display = 'none';
  if (tab === 'sheets') initGsPanel();
}

/* ════════════════════════════════════════════════════
   GOOGLE SHEETS 연동
════════════════════════════════════════════════════ */
const GS_KEY = 'gs_webapp_url';

function loadGsUrl() { return localStorage.getItem(GS_KEY) || ''; }
function saveGsUrl() {
  const val = (document.getElementById('gsUrlInput')?.value || '').trim();
  if (!val.startsWith('https://script.google.com/')) {
    gsLog('⚠️ 올바른 Apps Script URL이 아닙니다.', 'err'); return;
  }
  localStorage.setItem(GS_KEY, val);
  setGsBtnsEnabled(true);
  gsLog('✓ URL 저장됨', 'ok');
  document.getElementById('gsUrlInput')?.classList.replace('gs-err','gs-ok');
  document.getElementById('gsUrlStatus').textContent = '✓ 저장됨';
}
function gsUrlChanged() {
  document.getElementById('gsUrlStatus').textContent = '';
  document.getElementById('gsUrlInput')?.classList.remove('gs-ok','gs-err');
}
function setGsBtnsEnabled(on) {
  ['gsPushBtn','gsPullBtn'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.disabled = !on;
  });
}
function gsLog(msg, cls) {
  const el = document.getElementById('gsLog');
  if (!el) return;
  el.textContent = msg;
  el.className = 'bm-gs-log ' + (cls || '');
}
function initGsPanel() {
  const url = loadGsUrl();
  const inp = document.getElementById('gsUrlInput');
  if (inp) {
    inp.value = url;
    if (url) { inp.classList.add('gs-ok'); document.getElementById('gsUrlStatus').textContent = '✓ 저장됨'; }
  }
  setGsBtnsEnabled(!!url);
}

/* ── 자동 동기화 상태 표시 ──────────────────────────── */
function setSyncIndicator(state) {
  // state: 'syncing' | 'ok' | 'err' | ''
  let el = document.getElementById('syncIndicator');
  if (!el) {
    el = document.createElement('div');
    el.id = 'syncIndicator';
    el.style.cssText = [
      'position:fixed','top:14px','right:18px',
      'font-size:12px','font-weight:600','padding:5px 12px',
      'border-radius:20px','z-index:8000','transition:opacity .4s',
      'pointer-events:none','opacity:0',
    ].join(';');
    document.body.appendChild(el);
  }
  clearTimeout(el._t);
  if (state === 'syncing') {
    el.textContent = '☁ 동기화 중…';
    el.style.cssText += ';background:rgba(30,50,100,.85);color:#8aabff;opacity:1';
  } else if (state === 'ok') {
    el.textContent = '✓ 동기화됨';
    el.style.cssText += ';background:rgba(20,80,50,.85);color:#5fd19b;opacity:1';
    el._t = setTimeout(() => { el.style.opacity = '0'; }, 3000);
  } else if (state === 'err') {
    el.textContent = '⚠ 동기화 실패';
    el.style.cssText += ';background:rgba(100,20,20,.85);color:#ff9aaf;opacity:1';
    el._t = setTimeout(() => { el.style.opacity = '0'; }, 5000);
  } else {
    el.style.opacity = '0';
  }
}

/* ── 자동 Push (저장 시 백그라운드) ────────────────── */
async function autoSyncToSheets() {
  const url = loadGsUrl();
  if (!url) return;
  setSyncIndicator('syncing');
  try {
    const res  = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain' },
      body: JSON.stringify(loadAllEdit()),
    });
    const json = await res.json();
    setSyncIndicator(json.status === 'ok' ? 'ok' : 'err');
  } catch { setSyncIndicator('err'); }
}

/* ── 자동 Pull (페이지 로드 시 백그라운드) ──────────── */
async function autoSyncFromSheets() {
  const url = loadGsUrl();
  if (!url) return;
  setSyncIndicator('syncing');
  try {
    const res  = await fetch(url + '?t=' + Date.now());
    const data = await res.json();
    if (typeof data !== 'object' || Array.isArray(data) || !Object.keys(data).length) {
      setSyncIndicator('');
      return;
    }
    const merged = { ...loadAllEdit(), ...data };
    localStorage.setItem(EDIT_KEY, JSON.stringify(merged));
    renderStores(); updateHeroChart(); updateBrandCharts();
    setSyncIndicator('ok');
    showImportToast(Object.keys(data).length, true);
  } catch { setSyncIndicator('err'); }
}

/* ── 수동 Push 버튼 ──────────────────────────────── */
async function syncToSheets() {
  const url = loadGsUrl();
  if (!url) { gsLog('Apps Script URL을 먼저 저장하세요.', 'err'); return; }

  gsLog('⏳ 저장 중…', 'ing');
  document.getElementById('gsPushBtn').disabled = true;

  try {
    const data = loadAllEdit();
    const res  = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain' },
      body: JSON.stringify(data),
    });
    const json = await res.json();
    if (json.status === 'ok') {
      gsLog(`✅ ${json.rows}개 점포 저장 완료 (${new Date().toLocaleTimeString()})`, 'ok');
    } else {
      gsLog('❌ 오류: ' + (json.message || '알 수 없는 오류'), 'err');
    }
  } catch(e) {
    gsLog('❌ 네트워크 오류: ' + e.message, 'err');
  } finally {
    document.getElementById('gsPushBtn').disabled = false;
  }
}

/* ── 수동 Pull 버튼 ──────────────────────────────── */
async function syncFromSheets() {
  const url = loadGsUrl();
  if (!url) { gsLog('Apps Script URL을 먼저 저장하세요.', 'err'); return; }

  gsLog('⏳ 불러오는 중…', 'ing');
  document.getElementById('gsPullBtn').disabled = true;

  try {
    const res  = await fetch(url + '?t=' + Date.now());
    const data = await res.json();

    if (typeof data !== 'object' || Array.isArray(data))
      throw new Error('응답 형식이 올바르지 않습니다.');

    const cnt = Object.keys(data).length;
    if (cnt === 0) { gsLog('⚠️ Sheets에 저장된 데이터가 없습니다.', 'err'); return; }

    const merged = { ...loadAllEdit(), ...data };
    localStorage.setItem(EDIT_KEY, JSON.stringify(merged));
    renderStores(); updateHeroChart(); updateBrandCharts();
    gsLog(`✅ ${cnt}개 점포 데이터 적용 완료 (${new Date().toLocaleTimeString()})`, 'ok');

  } catch(e) {
    gsLog('❌ 불러오기 실패: ' + e.message, 'err');
  } finally {
    document.getElementById('gsPullBtn').disabled = false;
  }
}

/* ── URL-safe Base64 인코딩 (+ → -, / → _, = 제거) ── */
function encodeShareData(obj) {
  return btoa(unescape(encodeURIComponent(JSON.stringify(obj))))
    .replace(/\+/g, '-').replace(/\//g, '_').replace(/=/g, '');
}
function decodeShareData(str) {
  /* URL에서 공백으로 바뀐 + 복원 + URL-safe base64 → 표준 base64 */
  str = str.replace(/ /g, '-').replace(/-/g, '+').replace(/_/g, '/');
  while (str.length % 4) str += '=';
  return JSON.parse(decodeURIComponent(escape(atob(str))));
}

/* ── 전역 공유 버튼 (hero / comp header) ───────────── */
function copyShareLink() {
  const data    = loadAllEdit();
  const encoded = encodeShareData(data);
  const url     = location.href.split('#')[0] + '#share=' + encoded;
  navigator.clipboard.writeText(url).then(() => {
    ['heroShareBtn','compShareBtn'].forEach(id => {
      const btn = document.getElementById(id);
      if (!btn) return;
      btn.classList.add('copied');
      const txt = btn.querySelector('span') || btn;
      const prev = txt.textContent;
      txt.textContent = '✓ 복사됨!';
      setTimeout(() => { btn.classList.remove('copied'); txt.textContent = prev; }, 2200);
    });
    const el = document.getElementById('shareCopied');
    if (el) { el.classList.add('show'); setTimeout(() => el.classList.remove('show'), 2500); }
  });
}

/* ── 모달 내 공유 URL 표시 ──────────────────────────── */
function copyShareLinkFromModal() {
  const data    = loadAllEdit();
  const encoded = encodeShareData(data);
  const url     = location.href.split('#')[0] + '#share=' + encoded;

  const box   = document.getElementById('shareUrlBox');
  const input = document.getElementById('shareUrlInput');
  const copied = document.getElementById('shareUrlCopied');
  box.style.display = 'flex';
  input.value = url;
  input.select();

  navigator.clipboard.writeText(url).then(() => {
    copied.style.display = 'block';
    copied.style.animation = 'none';
    void copied.offsetWidth;                  // reflow → 애니메이션 재시작
    copied.style.animation = 'fadeOut 2.5s forwards';
    const btn = document.getElementById('modalShareBtn');
    if (btn) { btn.textContent = '✓ 복사됨!'; setTimeout(() => { btn.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="14" height="14"><circle cx="18" cy="5" r="3"/><circle cx="6" cy="12" r="3"/><circle cx="18" cy="19" r="3"/><line x1="8.59" y1="13.51" x2="15.42" y2="17.49"/><line x1="15.41" y1="6.51" x2="8.59" y2="10.49"/></svg> 공유 URL 복사`; }, 2200); }
  });
}

/* ── JSON 내보내기 ──────────────────────────────────── */
function exportJson() {
  const data = loadAllEdit();
  const json = JSON.stringify(data, null, 2);
  const blob = new Blob([json], { type: 'application/json' });
  const url  = URL.createObjectURL(blob);
  const a    = document.createElement('a');
  a.href = url; a.download = '백화점_데이터_' + new Date().toISOString().slice(0,10) + '.json';
  a.click(); URL.revokeObjectURL(url);
}

/* ── JSON 가져오기 ──────────────────────────────────── */
function jsonDrop(e) {
  e.preventDefault();
  document.getElementById('jsonDropzone').classList.remove('drag-over');
  const file = e.dataTransfer.files[0];
  if (file) processJsonFile(file);
}
function jsonFileSelected(e) {
  const file = e.target.files[0];
  if (file) processJsonFile(file);
  e.target.value = '';
}
function processJsonFile(file) {
  const reader = new FileReader();
  reader.onload = function(e) {
    try {
      const incoming = JSON.parse(e.target.result);
      if (typeof incoming !== 'object' || Array.isArray(incoming))
        throw new Error('올바른 형식이 아닙니다.');
      const merged = { ...loadAllEdit(), ...incoming };
      localStorage.setItem(EDIT_KEY, JSON.stringify(merged));
      renderStores(); updateHeroChart(); updateBrandCharts();
      const cnt = Object.keys(incoming).length;
      const successEl = document.getElementById('bulkSuccess');
      document.getElementById('bulkSuccessMsg').textContent = `JSON 가져오기 완료 — ${cnt}개 점포 데이터 적용됨`;
      successEl.style.display = 'flex';
    } catch(err) {
      alert('JSON 파일 오류: ' + err.message);
    }
  };
  reader.readAsText(file, 'utf-8');
}

function importShareFromUrl() {
  const hash = location.hash;
  if (!hash.startsWith('#share=')) return;
  try {
    const decoded  = decodeShareData(hash.slice(7));
    const existing = loadAllEdit();
    const merged   = { ...existing, ...decoded };
    localStorage.setItem(EDIT_KEY, JSON.stringify(merged));
    history.replaceState(null, '', location.pathname + location.search);

    /* URL에서 데이터 복원 후 UI 갱신 */
    renderStores();
    updateHeroChart();
    updateBrandCharts();

    /* 사용자에게 가져오기 성공 알림 */
    showImportToast(Object.keys(decoded).length);
  } catch(e) {
    console.warn('URL 공유 데이터 복원 실패:', e);
  }
}

function showImportToast(cnt, fromSheets) {
  let toast = document.getElementById('importToast');
  if (!toast) {
    toast = document.createElement('div');
    toast.id = 'importToast';
    toast.style.cssText = [
      'position:fixed','bottom:28px','left:50%','transform:translateX(-50%) translateY(80px)',
      'background:rgba(26,35,56,.97)','color:#e8eaf6','padding:13px 26px','border-radius:12px',
      'font-size:14px','font-weight:600','box-shadow:0 8px 32px rgba(0,0,0,.55)',
      'border:1px solid rgba(100,160,255,.35)','z-index:9999',
      'transition:transform .35s cubic-bezier(.34,1.56,.64,1), opacity .35s ease',
      'opacity:0','pointer-events:none','white-space:nowrap',
    ].join(';');
    document.body.appendChild(toast);
  }
  toast.textContent = fromSheets
    ? `☁ Google Sheets 동기화 완료 — ${cnt}개 점포 데이터 적용됨`
    : `✅ 공유 데이터 복원 완료 — ${cnt}개 점포 정보가 적용되었습니다`;
  /* 슬라이드 업 */
  requestAnimationFrame(() => {
    toast.style.opacity = '1';
    toast.style.transform = 'translateX(-50%) translateY(0)';
  });
  clearTimeout(toast._timer);
  toast._timer = setTimeout(() => {
    toast.style.opacity = '0';
    toast.style.transform = 'translateX(-50%) translateY(80px)';
  }, 4000);
}

/* ════════════════════════════════════════════════════
   TRENDS
════════════════════════════════════════════════════ */
function renderTrends() {
  const C = {
    '삼성행사': { bg:'rgba(20,40,160,.28)',  color:'#8aabff', border:'rgba(20,40,160,.45)' },
    'LG행사':   { bg:'rgba(165,0,52,.22)',   color:'#ff9aaf', border:'rgba(165,0,52,.38)'  },
    '업계이슈': { bg:'rgba(45,106,79,.28)',  color:'#5fd19b', border:'rgba(45,106,79,.45)' },
    '행사':     { bg:'rgba(107,76,17,.28)',  color:'#f5c842', border:'rgba(107,76,17,.45)' },
    '리뉴얼':   { bg:'rgba(92,77,138,.28)',  color:'#b49eff', border:'rgba(92,77,138,.45)' },
  };
  document.getElementById('trendsTrack').innerHTML =
    [...TRENDS,...TRENDS].map(t => {
      const c = C[t.category] || C['행사'];
      return `
<div class="trend-card">
  <div class="trend-top">
    <span class="trend-badge"
          style="background:${c.bg};color:${c.color};border:1px solid ${c.border}"
    >${t.category}</span>
    ${t.hot?'<span class="trend-hot">HOT</span>':''}
    <span class="trend-store">${t.store}</span>
  </div>
  <div class="trend-title">${t.title}</div>
  <div class="trend-content">${t.content}</div>
</div>`;
    }).join('');
}

/* ════════════════════════════════════════════════════
   INIT
════════════════════════════════════════════════════ */
document.addEventListener('DOMContentLoaded', () => {
  /* URL 공유 데이터 복원 */
  importShareFromUrl();

  /* Google Sheets 자동 Pull (GS URL 저장돼 있으면 즉시 동기화) */
  autoSyncFromSheets();

  /* 통계 */
  const totalRev = STORES.reduce((s,x) => s+x.revenue, 0);
  document.getElementById('hMetaStores').textContent  = STORES.length;
  document.getElementById('hMetaRevenue').textContent = (totalRev/10000).toFixed(1);

  /* 날짜 */
  const now = new Date();
  const pad = n => String(n).padStart(2,'0');
  const ds  = `${now.getFullYear()}.${pad(now.getMonth()+1)}.${pad(now.getDate())}`;
  const hd  = document.getElementById('heroDate');
  const td  = document.getElementById('trendsDate');
  if (hd) hd.textContent = ds;
  if (td) td.textContent = ds + ' 기준';

  /* 히어로 검색 */
  document.getElementById('heroInp').addEventListener('input', e => {
    searchQuery = e.target.value.trim();
    document.getElementById('heroClr').classList.toggle('on', searchQuery.length > 0);
    if (searchQuery) activateResults(true);
  });
  document.getElementById('heroInp').addEventListener('keydown', e => {
    if (e.key === 'Enter')  activateResults(true);
    if (e.key === 'Escape') backToHero();
  });

  /* 컴팩트 검색 */
  document.getElementById('compInp').addEventListener('input', handleCompSearch);
  document.getElementById('compInp').addEventListener('keydown', e => {
    if (e.key === 'Escape') closeDetail();
  });

  /* 시계 */
  tick(); setInterval(tick, 1000);

  /* 도넛 차트 초기 렌더 */
  updateHeroChart();
  updateBrandCharts();

  renderTrends();
});

/* ════════════════════════════════════════════════════
   EXCEL  다운로드
════════════════════════════════════════════════════ */
function downloadExcel() {
  const allEdit = loadAllEdit();
  const rows = STORES.map(s => {
    const ed    = allEdit[String(s.id)] || {};
    const sr    = Number(ed.samsungRevenue) || 0;
    const lr    = Number(ed.lgRevenue) || 0;
    const total = sr + lr;
    return {
      '브랜드':                s.brand,
      '지점명':                s.name,
      '시/도':                 s.city,
      '주소':                  s.address,
      '개점연도':              s.openYear || '',
      '개점일':                s.openDate || '',
      '연면적(㎡)':            s.totalArea || '',
      '영업면적(㎡)':          s.operatingArea || '',
      '입점 브랜드 수':        s.brandCount || '',
      '임직원 수':             s.employees || '',
      '2025년 매출 추정(억원)': s.revenue || '',
      '상권 현황':             s.tradeArea || '',
      '백화점 특징':           (s.features||[]).join(', '),
      '삼성 매장 위치':        s.samsung || '',
      '삼성 매장 면적(㎡)':    ed.samsungArea || '',
      '삼성 매출(억원)':       ed.samsungRevenue || '',
      'LG 매장 위치':          s.lg || '',
      'LG 매장 면적(㎡)':      ed.lgArea || '',
      'LG 매출(억원)':         ed.lgRevenue || '',
      '애플 입점 여부':        ed.apple || '미확인',
      'Dacor 입점 여부':       ed.daeco || '미확인',
      '삼성 경쟁력(%)':        total > 0 ? Math.round(sr/total*100) + '%' : '',
      'LG 경쟁력(%)':          total > 0 ? (100 - Math.round(sr/total*100)) + '%' : '',
    };
  });

  const ws = XLSX.utils.json_to_sheet(rows);

  /* 열 너비 자동 조정 */
  const colWidths = Object.keys(rows[0]).map(key => {
    const maxLen = Math.max(
      key.length,
      ...rows.map(r => String(r[key] ?? '').length)
    );
    return { wch: Math.min(maxLen + 2, 40) };
  });
  ws['!cols'] = colWidths;

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '백화점현황');
  XLSX.writeFile(wb, '국내주요백화점현황.xlsx');
}
