const worker = new Worker('worker.js');

let overviewData = [];
let shockChartInstance = null;
let linkageChartInstance = null;

const statusEl = document.getElementById('pyodideStatus');
const btnLoadDefault = document.getElementById('btnLoadDefault');
const fileUpload = document.getElementById('fileUpload');
const sheetSelect = document.getElementById('sheetSelect');
const sectorSearch = document.getElementById('sectorSearch');

// 탭 전환 이벤트
document.querySelectorAll('.tab-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
    document.querySelectorAll('.tab-content').forEach(c => c.classList.remove('active'));
    btn.classList.add('active');
    document.getElementById(btn.dataset.tab).classList.add('active');
  });
});

// Worker 메시지 수신
worker.onmessage = (e) => {
  const { type, payload, error } = e.data;
  if (error) {
    alert('분석 오류: ' + error);
    return;
  }

  switch (type) {
    case 'READY':
      statusEl.innerHTML = '<span class="dot ready"></span> Pyodide 분석 엔진 준비 완료';
      btnLoadDefault.disabled = false;
      break;

    case 'SHEETS_LOADED':
      sheetSelect.innerHTML = '';
      payload.sheets.forEach(s => {
        const opt = document.createElement('option');
        opt.value = s;
        opt.textContent = s;
        sheetSelect.appendChild(opt);
      });
      sheetSelect.disabled = false;
      sectorSearch.disabled = false;
      // 첫 번째 시트 자동 분석 요청
      worker.postMessage({ type: 'PARSE_SHEET', sheetName: payload.sheets[0] });
      break;

    case 'SHEET_PARSED':
      renderOverview(payload);
      populateSectorDropdowns(payload.sectors);
      break;

    case 'SHOCK_RESULT':
      renderShockResult(payload);
      break;

    case 'LINKAGE_RESULT':
      renderLinkageResult(payload);
      break;

    case 'CONC_RESULT':
      renderConcResult(payload);
      break;

    case 'BOTTLE_RESULT':
      renderBottleResult(payload);
      break;
  }
};

// 기본 엑셀 파일 로드 (data/io-2023.xlsx)
btnLoadDefault.addEventListener('click', async () => {
  try {
    btnLoadDefault.textContent = '데이터 로딩 중...';
    const res = await fetch('data/io-2023.xlsx');
    if (!res.ok) throw new Error('data/io-2023.xlsx 파일을 찾을 수 없습니다.');
    const buffer = await res.arrayBuffer();
    worker.postMessage({ type: 'LOAD_EXCEL', buffer }, [buffer]);
    btnLoadDefault.textContent = '기본 데이터 로드 완료';
  } catch (err) {
    alert(err.message);
    btnLoadDefault.textContent = '기본 데이터 로드 (data/io-2023.xlsx)';
  }
});

// 사용자 로컬 엑셀 업로드
fileUpload.addEventListener('change', async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  const buffer = await file.arrayBuffer();
  worker.postMessage({ type: 'LOAD_EXCEL', buffer }, [buffer]);
});

// 시트(대/중/소/기본부문) 변경 시
sheetSelect.addEventListener('change', (e) => {
  if (e.target.value) {
    worker.postMessage({ type: 'PARSE_SHEET', sheetName: e.target.value });
  }
});

// 산업 검색 필터링
sectorSearch.addEventListener('input', (e) => {
  const kw = e.target.value.trim().toLowerCase();
  const filtered = overviewData.filter(row =>
    row.code.toLowerCase().includes(kw) || row.name.toLowerCase().includes(kw)
  );
  renderOverviewRows(filtered);
});

function renderOverview(data) {
  overviewData = data.rows;
  document.getElementById('kpiSection').style.display = 'grid';
  document.getElementById('kpiSheetName').textContent = data.sheetName;
  document.getElementById('kpiSectorCount').textContent = `${data.rows.length}개 부문`;
  document.getElementById('kpiTotalOutput').textContent = `${Number(data.summary.totalOutput).toLocaleString()} 십억 원`;
  document.getElementById('kpiAvgVaRate').textContent = `${data.summary.avgVaRate.toFixed(2)}%`;

  if (data.unitNote) {
    document.getElementById('unitDisplay').textContent = `※ 감지된 시트 단위: ${data.unitNote} | 계수: 무차원 지수`;
  }

  document.getElementById('descStatsBar').innerHTML = `
    <span><strong>기술통계 (부가가치율 기준):</strong></span>
    <span>평균: <b>${data.summary.avgVaRate.toFixed(2)}%</b></span>
    <span>표준편차: <b>${data.summary.stdVaRate.toFixed(2)}%</b></span>
    <span>중앙값: <b>${data.summary.medianVaRate.toFixed(2)}%</b></span>
    <span>최댓값: <b>${data.summary.maxVaRate.toFixed(2)}%</b></span>
    <span>최솟값: <b>${data.summary.minVaRate.toFixed(2)}%</b></span>
  `;

  renderOverviewRows(overviewData);
}

function renderOverviewRows(rows) {
  const tbody = document.querySelector('#overviewTable tbody');
  tbody.innerHTML = '';
  rows.forEach(r => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${r.code}</td>
      <td><strong>${r.name}</strong></td>
      <td>${r.output.toLocaleString(undefined, { maximumFractionDigits: 1 })}</td>
      <td>${r.interInput.toLocaleString(undefined, { maximumFractionDigits: 1 })}</td>
      <td>${r.valueAdded.toLocaleString(undefined, { maximumFractionDigits: 1 })}</td>
      <td>${r.interRate.toFixed(2)}%</td>
      <td>${r.vaRate.toFixed(2)}%</td>
    `;
    tbody.appendChild(tr);
  });
}

function populateSectorDropdowns(sectors) {
  const s1 = document.getElementById('shockSectorSelect');
  const s2 = document.getElementById('bottleSectorSelect');
  s1.innerHTML = '';
  s2.innerHTML = '';
  sectors.forEach((sec, idx) => {
    const opt1 = new Option(`[${sec.code}] ${sec.name}`, idx);
    const opt2 = new Option(`[${sec.code}] ${sec.name}`, idx);
    s1.add(opt1);
    s2.add(opt2);
  });
}

// 2. 최종수요 파급효과 실행
document.getElementById('btnRunShock').addEventListener('click', () => {
  const idx = parseInt(document.getElementById('shockSectorSelect').value, 10);
  const amount = parseFloat(document.getElementById('shockAmount').value);
  worker.postMessage({ type: 'RUN_SHOCK', sectorIdx: idx, amount });
});

function renderShockResult(res) {
  document.getElementById('shockResultArea').style.display = 'block';
  document.getElementById('resTotalProd').textContent = `${res.totalProd.toLocaleString(undefined, { maximumFractionDigits: 2 })} 십억 원`;
  document.getElementById('resProdMult').textContent = res.prodMultiplier.toFixed(4);
  document.getElementById('resTotalVa').textContent = `${res.totalVa.toLocaleString(undefined, { maximumFractionDigits: 2 })} 십억 원`;
  document.getElementById('resVaMult').textContent = res.vaMultiplier.toFixed(4);

  const tbody = document.querySelector('#shockTable tbody');
  tbody.innerHTML = '';
  res.topImpacts.forEach((item, i) => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${i + 1}</td>
      <td><strong>${item.name}</strong></td>
      <td>${item.prodImpact.toLocaleString(undefined, { maximumFractionDigits: 2 })}</td>
      <td>${item.share.toFixed(2)}%</td>
      <td>${item.vaImpact.toLocaleString(undefined, { maximumFractionDigits: 2 })}</td>
    `;
    tbody.appendChild(tr);
  });

  const top10 = res.topImpacts.slice(0, 10);
  if (shockChartInstance) shockChartInstance.destroy();
  shockChartInstance = new Chart(document.getElementById('shockChart'), {
    type: 'bar',
    data: {
      labels: top10.map(d => d.name),
      datasets: [{
        label: '생산유발액 (십억 원)',
        data: top10.map(d => d.prodImpact),
        backgroundColor: '#b91c1c'
      }]
    },
    options: { responsive: true, maintainAspectRatio: false }
  });
}

// 3. 전후방 연쇄효과 실행
document.getElementById('btnRunLinkage').addEventListener('click', () => {
  worker.postMessage({ type: 'RUN_LINKAGE' });
});

function renderLinkageResult(res) {
  const tbody = document.querySelector('#linkageTable tbody');
  tbody.innerHTML = '';
  res.items.forEach(item => {
    let badgeClass = 'tag-indep';
    if (item.category.includes('핵심')) badgeClass = 'tag-core';
    else if (item.category.includes('최종')) badgeClass = 'tag-final';
    else if (item.category.includes('기초')) badgeClass = 'tag-base';

    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${item.code}</td>
      <td><strong>${item.name}</strong></td>
      <td>${item.backward.toFixed(4)}</td>
      <td>${item.forward.toFixed(4)}</td>
      <td><span class="tag ${badgeClass}">${item.category}</span></td>
    `;
    tbody.appendChild(tr);
  });

  if (linkageChartInstance) linkageChartInstance.destroy();
  linkageChartInstance = new Chart(document.getElementById('linkageChart'), {
    type: 'scatter',
    data: {
      datasets: [{
        label: '산업별 연쇄효과 (X: 영향력계수, Y: 감응도계수)',
        data: res.items.map(d => ({ x: d.backward, y: d.forward, label: d.name })),
        backgroundColor: '#dc2626'
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      scales: {
        x: { title: { display: true, text: '영향력계수 (후방연쇄효과)' } },
        y: { title: { display: true, text: '감응도계수 (전방연쇄효과)' } }
      }
    }
  });
}

// 4. 집중도 통계 실행
document.getElementById('btnRunConc').addEventListener('click', () => {
  worker.postMessage({ type: 'RUN_CONCENTRATION' });
});

function renderConcResult(res) {
  const tbody = document.querySelector('#concTable tbody');
  tbody.innerHTML = '';
  res.items.forEach(item => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td><strong>${item.name}</strong></td>
      <td>${item.inHHI.toFixed(1)}</td>
      <td>${item.inCR3.toFixed(2)}%</td>
      <td>${item.outHHI.toFixed(1)}</td>
      <td>${item.outCR3.toFixed(2)}%</td>
      <td>${item.grade}</td>
    `;
    tbody.appendChild(tr);
  });
}

// 5. 공급망 병목 분석 실행
document.getElementById('btnRunBottle').addEventListener('click', () => {
  const idx = parseInt(document.getElementById('bottleSectorSelect').value, 10);
  const dropRate = parseFloat(document.getElementById('bottleDropRate').value);
  worker.postMessage({ type: 'RUN_BOTTLENECK', sectorIdx: idx, dropRate });
});

function renderBottleResult(res) {
  const tbody = document.querySelector('#bottleTable tbody');
  tbody.innerHTML = '';
  res.items.forEach((item, i) => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${i + 1}</td>
      <td><strong>${item.name}</strong></td>
      <td>${item.depRate.toFixed(2)}%</td>
      <td>${item.lossAmount.toLocaleString(undefined, { maximumFractionDigits: 2 })}</td>
      <td><span class="tag ${item.risk === '고위험' ? 'tag-core' : 'tag-final'}">${item.risk}</span></td>
    `;
    tbody.appendChild(tr);
  });
}

// CSV 내보내기 유틸리티
function exportCurrentTable(tableId, filename) {
  const rows = Array.from(document.querySelectorAll(`#${tableId} tr`));
  const csv = rows.map(row =>
    Array.from(row.querySelectorAll('th, td'))
      .map(cell => `"${cell.innerText.replace(/"/g, '""')}"`)
      .join(',')
  ).join('\n');

  const blob = new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' });
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = filename;
  link.click();
}
