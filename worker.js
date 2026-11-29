importScripts('https://cdn.jsdelivr.net/pyodide/v0.25.1/full/pyodide.js');

let pyodide = null;

async function initPyodide() {
  try {
    pyodide = await loadPyodide();
    // openpyxl 대신 Pyodide 내장 패키지인 numpy, pandas만 로드
    await pyodide.loadPackage(['numpy', 'pandas']);
    const modelCode = await (await fetch('model.py')).text();
    pyodide.runPython(modelCode);
    self.postMessage({ type: 'READY' });
  } catch (err) {
    self.postMessage({ error: 'Pyodide 초기화 실패: ' + err.message });
  }
}

initPyodide();

self.onmessage = async (e) => {
  const { type } = e.data;
  try {
    if (!pyodide) {
      throw new Error('Pyodide가 아직 초기화되지 않았습니다.');
    }
    if (type === 'LOAD_EXCEL') {
      const uint8 = new Uint8Array(e.data.buffer);
      pyodide.FS.writeFile('/input.xlsx', uint8);
      const resJson = pyodide.runPython(`load_workbook_sheets('/input.xlsx')`);
      self.postMessage({ type: 'SHEETS_LOADED', payload: JSON.parse(resJson) });
    } else if (type === 'PARSE_SHEET') {
      const sheetName = JSON.stringify(e.data.sheetName);
      const resJson = pyodide.runPython(`parse_io_sheet('/input.xlsx', ${sheetName})`);
      self.postMessage({ type: 'SHEET_PARSED', payload: JSON.parse(resJson) });
    } else if (type === 'RUN_SHOCK') {
      const { sectorIdx, amount } = e.data;
      const resJson = pyodide.runPython(`calc_demand_shock(${sectorIdx}, ${amount})`);
      self.postMessage({ type: 'SHOCK_RESULT', payload: JSON.parse(resJson) });
    } else if (type === 'RUN_LINKAGE') {
      const resJson = pyodide.runPython(`calc_linkage_effects()`);
      self.postMessage({ type: 'LINKAGE_RESULT', payload: JSON.parse(resJson) });
    } else if (type === 'RUN_CONCENTRATION') {
      const resJson = pyodide.runPython(`calc_concentration_stats()`);
      self.postMessage({ type: 'CONC_RESULT', payload: JSON.parse(resJson) });
    } else if (type === 'RUN_BOTTLENECK') {
      const { sectorIdx, dropRate } = e.data;
      const resJson = pyodide.runPython(`calc_supply_bottleneck(${sectorIdx}, ${dropRate})`);
      self.postMessage({ type: 'BOTTLE_RESULT', payload: JSON.parse(resJson) });
    }
  } catch (err) {
    self.postMessage({ error: err.message });
  }
};
