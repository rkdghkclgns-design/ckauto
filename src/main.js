// 씨케이오토(주) 결산자동화 - 웹 버전 entrypoint
import './style.css';
import { saveAs } from 'file-saver';
import { buildMonthlyClosing } from './monthlyClosing.js';
import { buildSettlementReport } from './settlement.js';

const state = {
  boryeong: null,
  hq: null,
  tplMonthly: { builtin: true, name: '월마감_템플릿.xlsx (내장)', buffer: null },
  tplSettlement: { builtin: true, name: '결산보고_템플릿.xlsx (내장)', buffer: null },
};

const $ = (s) => document.querySelector(s);
const $$ = (s) => document.querySelectorAll(s);

function showOverlay(msg) {
  $('#overlay-message').textContent = msg || '처리 중...';
  $('#overlay').style.display = 'flex';
}
function hideOverlay() { $('#overlay').style.display = 'none'; }

function toast(msg, kind = 'error') {
  const t = document.createElement('div');
  t.className = 'toast ' + (kind === 'success' ? 'success' : kind === 'warning' ? 'warning' : '');
  t.textContent = msg;
  document.body.appendChild(t);
  setTimeout(() => t.remove(), 4500);
}

function formatBytes(b) {
  if (b < 1024) return b + ' B';
  if (b < 1024 * 1024) return (b / 1024).toFixed(1) + ' KB';
  return (b / 1024 / 1024).toFixed(2) + ' MB';
}

function updateUI() {
  const bReady = !!state.boryeong;
  const hReady = !!state.hq;
  const bothReady = bReady && hReady;

  const cardB = $('#card-boryeong');
  const statusB = $('#status-boryeong');
  if (bReady) {
    cardB.classList.add('registered');
    statusB.innerHTML = `<span class="status-icon">✓</span><span class="status-text"><strong>${state.boryeong.name}</strong><span class="file-meta">${formatBytes(state.boryeong.size)} · ${new Date(state.boryeong.lastModified).toLocaleString('ko-KR')}</span></span>`;
    cardB.querySelector('[data-clear="보령"]').disabled = false;
  } else {
    cardB.classList.remove('registered');
    statusB.innerHTML = `<span class="status-icon">○</span><span class="status-text">미등록</span>`;
    cardB.querySelector('[data-clear="보령"]').disabled = true;
  }

  const cardH = $('#card-hq');
  const statusH = $('#status-hq');
  if (hReady) {
    cardH.classList.add('registered');
    statusH.innerHTML = `<span class="status-icon">✓</span><span class="status-text"><strong>${state.hq.name}</strong><span class="file-meta">${formatBytes(state.hq.size)} · ${new Date(state.hq.lastModified).toLocaleString('ko-KR')}</span></span>`;
    cardH.querySelector('[data-clear="본사"]').disabled = false;
  } else {
    cardH.classList.remove('registered');
    statusH.innerHTML = `<span class="status-icon">○</span><span class="status-text">미등록</span>`;
    cardH.querySelector('[data-clear="본사"]').disabled = true;
  }

  // Template status
  const tplMEl = $('#status-tpl-monthly');
  const tplMCard = $('#card-tpl-monthly');
  if (state.tplMonthly.builtin) {
    tplMEl.textContent = `기본 내장 템플릿 사용 중`;
    tplMCard.classList.remove('custom');
  } else {
    tplMEl.innerHTML = `<strong>커스텀:</strong> ${state.tplMonthly.name}`;
    tplMCard.classList.add('custom');
  }
  const tplSEl = $('#status-tpl-settlement');
  const tplSCard = $('#card-tpl-settlement');
  if (state.tplSettlement.builtin) {
    tplSEl.textContent = `기본 내장 템플릿 사용 중`;
    tplSCard.classList.remove('custom');
  } else {
    tplSEl.innerHTML = `<strong>커스텀:</strong> ${state.tplSettlement.name}`;
    tplSCard.classList.add('custom');
  }

  $('#btn-monthly').disabled = !bothReady;
  $('#btn-settlement').disabled = !bothReady;
  const warn = $('#settlement-warn');
  if (bothReady) warn.classList.remove('show');
  else warn.classList.add('show');
}

async function fileToArrayBuffer(file) {
  return await file.arrayBuffer();
}

async function fetchTemplate(name) {
  const url = new URL(`templates/${name}`, document.baseURI).href;
  const resp = await fetch(url);
  if (!resp.ok) throw new Error(`템플릿 다운로드 실패 (${resp.status}): ${url}`);
  return await resp.arrayBuffer();
}

async function validateDailyFile(file, kind) {
  // 시트명으로 빠른 검증
  const ExcelJS = (await import('exceljs')).default;
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await fileToArrayBuffer(file));
  const sheetNames = wb.worksheets.map((ws) => ws.name);
  let validKind = 'unknown';
  if (kind === '보령') {
    if (sheetNames.some((n) => /^\d+월\d+일$/.test(n))) validKind = '보령';
  } else if (kind === '본사') {
    if (sheetNames.some((n) => /본사/.test(n))) validKind = '본사';
  }
  return { sheetNames, validKind };
}

async function handlePick(kind, file) {
  if (!file) return;

  // 검증
  showOverlay(`${kind} 파일 검증 중...`);
  try {
    const v = await validateDailyFile(file, kind);
    hideOverlay();

    if (v.validKind !== kind) {
      const proceed = confirm(
        `선택한 파일이 ${kind} 일일마감 형식과 다른 것 같습니다.\n` +
        `시트 목록: ${v.sheetNames.join(', ')}\n\n그래도 등록하시겠습니까?`
      );
      if (!proceed) return;
    }
  } catch (e) {
    hideOverlay();
    toast(`파일을 읽을 수 없습니다: ${e.message}`, 'error');
    return;
  }

  // ArrayBuffer로 저장 (재사용 위해)
  const buffer = await fileToArrayBuffer(file);
  const fileInfo = {
    name: file.name,
    size: file.size,
    lastModified: file.lastModified,
    buffer,
  };

  if (kind === '보령') state.boryeong = fileInfo;
  else state.hq = fileInfo;

  updateUI();
  toast(`${kind} 일일마감 등록 완료`, 'success');
}

function handleClear(kind) {
  if (kind === '보령') state.boryeong = null;
  else state.hq = null;
  updateUI();
  // reset file input
  const input = document.querySelector(`input[data-pick="${kind}"]`);
  if (input) input.value = '';
}

async function handlePickTemplate(kind, file) {
  if (!file) return;
  try {
    const buffer = await fileToArrayBuffer(file);
    const info = { builtin: false, name: file.name, buffer };
    if (kind === '월마감') state.tplMonthly = info;
    else state.tplSettlement = info;
    updateUI();
    toast(`${kind} 템플릿이 변경되었습니다.`, 'success');
  } catch (e) {
    toast(`템플릿 로드 실패: ${e.message}`, 'error');
  }
}

async function handleResetTemplate(kind) {
  if (kind === '월마감') {
    state.tplMonthly = { builtin: true, name: '월마감_템플릿.xlsx (내장)', buffer: null };
  } else {
    state.tplSettlement = { builtin: true, name: '결산보고_템플릿.xlsx (내장)', buffer: null };
  }
  updateUI();
  toast(`${kind} 템플릿을 기본값으로 복원`, 'success');
  // reset input
  const input = document.querySelector(`input[data-pick-tpl="${kind}"]`);
  if (input) input.value = '';
}

async function getTemplateBuffer(kind) {
  const tpl = kind === '월마감' ? state.tplMonthly : state.tplSettlement;
  if (tpl.builtin) {
    const filename = kind === '월마감' ? '월마감_템플릿.xlsx' : '결산보고_템플릿.xlsx';
    return await fetchTemplate(filename);
  }
  return tpl.buffer;
}

async function handleMonthly() {
  if (!state.boryeong || !state.hq) {
    toast('두 일일마감 파일이 모두 등록되어야 합니다.', 'warning');
    return;
  }
  const monthLabel = $('#month-select').value;
  showOverlay('월마감 자료 생성 중...');
  try {
    const templateBuffer = await getTemplateBuffer('월마감');
    const { buffer, stats } = await buildMonthlyClosing({
      boryeongBuffer: state.boryeong.buffer,
      hqBuffer: state.hq.buffer,
      templateBuffer,
      monthLabel,
    });
    hideOverlay();
    const filename = `${monthLabel} 월마감(보령.본사).xlsx`;
    saveAs(new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), filename);
    toast('월마감 파일이 다운로드되었습니다.', 'success');
    showResult('월마감 자료', filename, stats);
  } catch (e) {
    hideOverlay();
    toast(e.message || '생성 실패', 'error');
    console.error(e);
  }
}

async function handleSettlement() {
  if (!state.boryeong || !state.hq) {
    toast('결산보고 생성을 위해 두 파일을 모두 등록해주세요.', 'warning');
    return;
  }
  const monthLabel = $('#month-select').value;
  showOverlay('결산보고 생성 중...');
  try {
    const templateBuffer = await getTemplateBuffer('결산보고');
    const { buffer, stats } = await buildSettlementReport({
      boryeongBuffer: state.boryeong.buffer,
      hqBuffer: state.hq.buffer,
      templateBuffer,
      monthLabel,
    });
    hideOverlay();
    const filename = `${monthLabel} 결산보고.xlsx`;
    saveAs(new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), filename);
    toast('결산보고가 다운로드되었습니다.', 'success');
    showResult('결산보고', filename, stats);
  } catch (e) {
    hideOverlay();
    toast(e.message || '생성 실패', 'error');
    console.error(e);
  }
}

function showResult(title, filename, stats) {
  const section = $('#result-section');
  const content = $('#result-content');
  section.style.display = 'block';
  const item = document.createElement('div');
  item.className = 'result-item';
  const statsHtml = stats ? `<div class="result-stats">${Object.entries(stats).map(([k, v]) => `<span><b>${k}</b>: ${typeof v === 'number' ? v.toLocaleString('ko-KR') : v}</span>`).join('')}</div>` : '';
  item.innerHTML = `
    <div class="result-item-text">
      <h4>📄 ${title} 생성 완료</h4>
      <div class="file-path">${filename}</div>
      ${statsHtml}
    </div>
  `;
  content.insertBefore(item, content.firstChild);
  section.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}

// === Event bindings ===
$$('input[data-pick]').forEach((input) => {
  input.addEventListener('change', (e) => {
    const file = e.target.files?.[0];
    handlePick(input.dataset.pick, file);
  });
});
$$('[data-clear]').forEach((btn) => btn.addEventListener('click', () => handleClear(btn.dataset.clear)));
$$('input[data-pick-tpl]').forEach((input) => {
  input.addEventListener('change', (e) => {
    const file = e.target.files?.[0];
    handlePickTemplate(input.dataset.pickTpl, file);
  });
});
$$('[data-reset-tpl]').forEach((btn) => btn.addEventListener('click', () => handleResetTemplate(btn.dataset.resetTpl)));
$('#btn-monthly').addEventListener('click', handleMonthly);
$('#btn-settlement').addEventListener('click', handleSettlement);

updateUI();
