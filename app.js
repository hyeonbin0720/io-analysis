const DATASET_FILES = {
  major: { path: "./data/io-2023-major.xlsx", label: "2023년 투입산출표(생산자가격) · 통합대분류 (33부문)" },
  medium: { path: "./data/io-2023-medium.xlsx", label: "2023년 투입산출표(생산자가격) · 통합중분류 (83부문)" },
  small: { path: "./data/io-2023-small.xlsx", label: "2023년 투입산출표(생산자가격) · 통합소분류 (165부문)" },
  basic: { path: "./data/io-2023-basic.xlsx", label: "2023년 투입산출표(생산자가격) · 기본부문 (380부문)" },
};

const worker = new Worker("./worker.js");
let msgId = 0;
const pending = new Map();

worker.onmessage = (e) => {
  const { id, ok, data, error } = e.data;
  if (!pending.has(id)) return;
  const { resolve, reject } = pending.get(id);
  pending.delete(id);
  if (ok) resolve(data);
  else reject(new Error(error));
};

function callWorker(type, payload, transfer = []) {
  const id = ++msgId;
  return new Promise((resolve, reject) => {
    pending.set(id, { resolve, reject });
    worker.postMessage({ id, type, payload }, transfer);
  });
}

// State
let currentSectors = [];
let currentSheetRows = [];
let linkageData = [];
let shocks = [];
let lastSimResults = [];

// DOM Elements
const datasetSelect = document.getElementById("dataset-select");
const loadBtn = document.getElementById("load-btn");
const customFileInput = document.getElementById("custom-file-input");
const statusText = document.getElementById("status-text");
const verifyOutput = document.getElementById("verify-output");

const sheetSelect = document.getElementById("sheet-select");
const sheetUnitBadge = document.getElementById("sheet-unit-badge");
const rowSearch = document.getElementById("row-search");
const rowSelect = document.getElementById("row-select");
const rowSummaryBar = document.getElementById("row-summary-bar");
const explorerTbody = document.querySelector("#explorer-table tbody");

const linkageSearch = document.getElementById("linkage-search");
const linkageSort = document.getElementById("linkage-sort");
const linkageTbody = document.querySelector("#linkage-table tbody");

const simSectorSearch = document.getElementById("sim-sector-search");
const simSectorSelect = document.getElementById("sim-sector-select");
const simAmount = document.getElementById("sim-amount");
const addShockBtn = document.getElementById("add-shock-btn");
const clearShocksBtn = document.getElementById("clear-shocks-btn");
const shockList = document.getElementById("shock-list");
const simStatus = document.getElementById("sim-status");
const simResultsDiv = document.getElementById("sim-results");
const simTbody = document.querySelector("#sim-table tbody");
const barChartDiv = document.getElementById("bar-chart");
const downloadCsvBtn = document.getElementById("download-csv-btn");

function fmtNum(val, isCoeff = false) {
  if (val === null || val === undefined || Number.isNaN(val)) return "-";
  if (isCoeff) return val.toFixed(6);
  return Math.round(val).toLocaleString("ko-KR");
}

function setControlsEnabled(enabled) {
  [
    sheetSelect, rowSearch, rowSelect,
    linkageSearch, linkageSort,
    simSectorSearch, simSectorSelect, simAmount,
    addShockBtn, clearShocksBtn
  ].forEach((el) => { el.disabled = !enabled; });
  document.querySelectorAll(".btn-chip[data-amt]").forEach((btn) => { btn.disabled = !enabled; });
}

async function processExcelBuffer(buffer, label) {
  loadBtn.disabled = true;
  setControlsEnabled(false);
  statusText.textContent = "Python(Pyodide) 엔진 로딩 및 엑셀 행렬 분석 중... (최초 1회 약 5~10초 소요)";

  try {
    const res = await callWorker("LOAD_EXCEL", { buffer, label }, [buffer]);
    currentSectors = res.sectors;
    linkageData = res.linkage;
    shocks = [];

    statusText.textContent = `불러오기 완료: ${label} (총 ${res.sheets.length}개 시트, ${res.sectors.length}개 산업 부문)`;
    verifyOutput.textContent = res.verify;

    // Populate sheets
    sheetSelect.innerHTML = res.sheets.map((s) => `<option value="${s}">${s}</option>`).join("");
    await onSheetChange();

    // Populate linkage table
    renderLinkageTable();

    // Populate simulator sectors
    populateSimSectors("");
    renderShockList();
    simResultsDiv.hidden = true;
    simStatus.textContent = "충격 대상 산업과 금액(백만원)을 입력한 뒤 '시나리오에 추가'를 누르세요.";

    setControlsEnabled(true);
  } catch (err) {
    statusText.textContent = `오류 발생: ${err.message}`;
    verifyOutput.textContent = err.stack || err.message;
  } finally {
    loadBtn.disabled = false;
  }
}

loadBtn.addEventListener("click", async () => {
  const key = datasetSelect.value;
  const info = DATASET_FILES[key];
  statusText.textContent = `${info.label} 파일을 내려받는 중...`;
  try {
    const resp = await fetch(info.path);
    if (!resp.ok) throw new Error(`HTTP ${resp.status} - 파일을 찾을 수 없습니다.`);
    const buf = await resp.arrayBuffer();
    await processExcelBuffer(buf, info.label);
  } catch (err) {
    statusText.textContent = `파일 다운로드 실패: ${err.message}`;
  }
});

customFileInput.addEventListener("change", async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  const buf = await file.arrayBuffer();
  await processExcelBuffer(buf, `사용자 업로드: ${file.name}`);
});

// Sheet & Row Explorer
async function onSheetChange() {
  const sheet = sheetSelect.value;
  if (!sheet) return;
  const meta = await callWorker("GET_SHEET_META", { sheet });
  sheetUnitBadge.textContent = `단위: ${meta.unit}`;
  currentSheetRows = meta.rows;
  rowSearch.value = "";
  filterAndPopulateRows("");
}

function filterAndPopulateRows(query) {
  const q = query.trim().toLowerCase();
  const filtered = currentSheetRows.filter(
    (r) => r.code.toLowerCase().includes(q) || r.name.toLowerCase().includes(q)
  );
  if (filtered.length === 0) {
    rowSelect.innerHTML = `<option value="">검색 결과 없음</option>`;
    explorerTbody.innerHTML = "";
    rowSummaryBar.hidden = true;
    return;
  }
  rowSelect.innerHTML = filtered
    .map((r) => `<option value="${r.idx}">[${r.code}] ${r.name}</option>`)
    .join("");
  onRowChange();
}

async function onRowChange() {
  const sheet = sheetSelect.value;
  const rowIdx = rowSelect.value;
  if (!sheet || rowIdx === "") return;

  const detail = await callWorker("GET_ROW_DETAIL", { sheet, rowIdx: Number(rowIdx) });
  const isCoeff = sheet.includes("계수") && !sheet.includes("유발액");

  // Summary strip for key totals
  const keyCols = detail.items.filter((it) => ["9090", "9190", "9290", "9310", "9329", "9390", "9802"].includes(it.code));
  if (keyCols.length > 0) {
    rowSummaryBar.hidden = false;
    rowSummaryBar.innerHTML = `<strong>[${detail.row_code}] ${detail.row_name}</strong> 주요 지표 요약 — ` +
      keyCols.map((k) => `${k.name}: <strong>${fmtNum(k.value, isCoeff || k.code === "9802")}</strong>`).join(" · ");
  } else {
    rowSummaryBar.hidden = true;
  }

  explorerTbody.innerHTML = detail.items
    .map((it) => {
      const isSummaryCol = ["9090", "9190", "9290", "9310", "9329", "9390", "9802"].includes(it.code);
      const valStr = fmtNum(it.value, isCoeff || it.code === "9802");
      const shareStr = it.share !== null ? `${it.share.toFixed(2)}%` : "-";
      return `<tr class="${isSummaryCol ? "highlight-row" : ""}">
        <td>${it.code}</td>
        <td>${it.name}</td>
        <td class="num">${valStr}</td>
        <td class="num">${shareStr}</td>
      </tr>`;
    })
    .join("");
}

sheetSelect.addEventListener("change", onSheetChange);
rowSearch.addEventListener("input", (e) => filterAndPopulateRows(e.target.value));
rowSelect.addEventListener("change", onRowChange);

// Linkage Table
function renderLinkageTable() {
  const q = linkageSearch.value.trim().toLowerCase();
  const sortMode = linkageSort.value;

  let rows = linkageData.filter(
    (r) => r.code.toLowerCase().includes(q) || r.name.toLowerCase().includes(q)
  );

  rows.sort((a, b) => {
    if (sortMode === "prod_desc") return b.prod_mult - a.prod_mult;
    if (sortMode === "va_desc") return b.va_mult - a.va_mult;
    if (sortMode === "imp_desc") return b.imp_mult - a.imp_mult;
    if (sortMode === "fl_desc") return b.backward - a.backward;
    if (sortMode === "bl_desc") return b.forward - a.forward;
    return a.code.localeCompare(b.code);
  });

  linkageTbody.innerHTML = rows
    .map((r) => `<tr>
      <td>${r.code}</td>
      <td>${r.name}</td>
      <td class="num">${r.prod_mult.toFixed(4)}</td>
      <td class="num">${r.va_mult.toFixed(4)}</td>
      <td class="num">${r.imp_mult.toFixed(4)}</td>
      <td class="num">${r.backward.toFixed(4)}</td>
      <td class="num">${r.forward.toFixed(4)}</td>
    </tr>`)
    .join("");
}

linkageSearch.addEventListener("input", renderLinkageTable);
linkageSort.addEventListener("change", renderLinkageTable);

// Simulator
function populateSimSectors(query) {
  const q = query.trim().toLowerCase();
  const filtered = currentSectors.filter(
    (s) => s.code.toLowerCase().includes(q) || s.name.toLowerCase().includes(q)
  );
  if (filtered.length === 0) {
    simSectorSelect.innerHTML = `<option value="">검색 결과 없음</option>`;
    return;
  }
  simSectorSelect.innerHTML = filtered
    .map((s) => `<option value="${s.code}">[${s.code}] ${s.name}</option>`)
    .join("");
}

simSectorSearch.addEventListener("input", (e) => populateSimSectors(e.target.value));

document.querySelectorAll(".btn-chip[data-amt]").forEach((btn) => {
  btn.addEventListener("click", () => {
    simAmount.value = btn.dataset.amt;
  });
});

addShockBtn.addEventListener("click", async () => {
  const code = simSectorSelect.value;
  const amount = Number(simAmount.value);
  if (!code || Number.isNaN(amount) || amount === 0) {
    alert("유효한 산업과 0이 아닌 금액(백만원)을 입력하세요.");
    return;
  }
  const sec = currentSectors.find((s) => s.code === code);
  const existing = shocks.find((item) => item.code === code);
  if (existing) {
    existing.amount += amount;
  } else {
    shocks.push({ code, name: sec ? sec.name : code, amount });
  }
  renderShockList();
  await executeSimulation();
});

clearShocksBtn.addEventListener("click", () => {
  shocks = [];
  renderShockList();
  simResultsDiv.hidden = true;
  simStatus.textContent = "시나리오가 초기화되었습니다. 새로운 충격을 추가하세요.";
});

function renderShockList() {
  shockList.innerHTML = shocks
    .map(
      (item, idx) => `<li class="shock-item">
        <span>[${item.code}] ${item.name}: <strong>+${item.amount.toLocaleString("ko-KR")} 백만원</strong></span>
        <button type="button" data-idx="${idx}" title="삭제">&times;</button>
      </li>`
    )
    .join("");

  shockList.querySelectorAll("button").forEach((btn) => {
    btn.addEventListener("click", async () => {
      shocks.splice(Number(btn.dataset.idx), 1);
      renderShockList();
      if (shocks.length === 0) {
        simResultsDiv.hidden = true;
        simStatus.textContent = "시나리오를 추가하세요.";
      } else {
        await executeSimulation();
      }
    });
  });
}

async function executeSimulation() {
  if (shocks.length === 0) return;
  simStatus.textContent = "레온티에프 역행렬 파급효과 계산 중...";
  const sim = await callWorker("SIMULATE", { shocks });
  lastSimResults = sim.results;

  simStatus.textContent = `총 ${shocks.length}개 산업 충격 시나리오 계산 완료 (단위: 백만원)`;
  simResultsDiv.hidden = false;

  document.getElementById("kpi-shock").textContent = fmtNum(sim.total_shock);
  document.getElementById("kpi-prod").textContent = fmtNum(sim.total_prod);
  document.getElementById("kpi-prod-mult").textContent = `백만원 (종합 생산유발계수: ${sim.prod_mult.toFixed(4)})`;

  document.getElementById("kpi-va").textContent = fmtNum(sim.total_va);
  document.getElementById("kpi-va-mult").textContent = `백만원 (종합 부가가치유발계수: ${sim.va_mult.toFixed(4)})`;

  document.getElementById("kpi-imp").textContent = fmtNum(sim.total_imp);
  document.getElementById("kpi-imp-mult").textContent = `백만원 (종합 수입유발계수: ${sim.imp_mult.toFixed(4)})`;

  // Top 15 Bar Chart
  const top15 = sim.results.slice(0, 15);
  const maxProd = Math.max(...top15.map((r) => Math.abs(r.prod)), 1);
  barChartDiv.innerHTML = top15
    .map((r) => {
      const pct = Math.min(100, (Math.abs(r.prod) / maxProd) * 100);
      return `<div class="bar-row">
        <div class="bar-label" title="[${r.code}] ${r.name}">[${r.code}] ${r.name}</div>
        <div class="bar-track"><div class="bar-fill" style="width:${pct.toFixed(1)}%"></div></div>
        <div class="bar-val">${fmtNum(r.prod)} 백만원</div>
      </div>`;
    })
    .join("");

  // Full Results Table
  simTbody.innerHTML = sim.results
    .map((r, i) => `<tr class="${r.shock !== 0 ? "highlight-row" : ""}">
      <td>${i + 1}</td>
      <td>${r.code}</td>
      <td>${r.name}</td>
      <td class="num">${fmtNum(r.shock)}</td>
      <td class="num">${fmtNum(r.prod)}</td>
      <td class="num">${r.share.toFixed(2)}%</td>
      <td class="num">${fmtNum(r.va)}</td>
      <td class="num">${fmtNum(r.imp)}</td>
    </tr>`)
    .join("");
}

downloadCsvBtn.addEventListener("click", () => {
  if (!lastSimResults.length) return;
  const header = ["순위", "산업코드", "산업명", "직접충격액(백만원)", "생산유발액(백만원)", "생산비중(%)", "부가가치유발액(백만원)", "수입유발액(백만원)"];
  const lines = [header.join(",")];
  lastSimResults.forEach((r, i) => {
    lines.push([
      i + 1,
      `"${r.code}"`,
      `"${r.name}"`,
      r.shock.toFixed(2),
      r.prod.toFixed(2),
      r.share.toFixed(4),
      r.va.toFixed(2),
      r.imp.toFixed(2),
    ].join(","));
  });
  const blob = new Blob(["﻿" + lines.join("
")], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "io-simulation-result.csv";
  a.click();
  URL.revokeObjectURL(url);
});
