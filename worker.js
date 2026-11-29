importScripts("https://cdn.jsdelivr.net/pyodide/v0.26.2/full/pyodide.js");

let pyodideReady = null;

async function initPyodide() {
  const pyodide = await loadPyodide();
  await pyodide.loadPackage(["numpy", "micropip"]);
  const micropip = pyodide.pyimport("micropip");
  await micropip.install("openpyxl");

  const modelResp = await fetch("./model.py");
  const modelCode = await modelResp.text();
  pyodide.FS.writeFile("model.py", modelCode);
  pyodide.runPython("import model");
  return pyodide;
}

self.onmessage = async (event) => {
  const { id, type, payload } = event.data;
  try {
    if (!pyodideReady) {
      pyodideReady = initPyodide();
    }
    const pyodide = await pyodideReady;

    if (type === "LOAD_EXCEL") {
      pyodide.globals.set("js_bytes", new Uint8Array(payload.buffer));
      pyodide.globals.set("js_label", payload.label);
      const resStr = pyodide.runPython("model.load_workbook_bytes(js_bytes, js_label)");
      self.postMessage({ id, ok: true, data: JSON.parse(resStr) });
    } else if (type === "GET_SHEET_META") {
      pyodide.globals.set("js_sheet", payload.sheet);
      const resStr = pyodide.runPython("model.get_sheet_meta(js_sheet)");
      self.postMessage({ id, ok: true, data: JSON.parse(resStr) });
    } else if (type === "GET_ROW_DETAIL") {
      pyodide.globals.set("js_sheet", payload.sheet);
      pyodide.globals.set("js_row_idx", payload.rowIdx);
      const resStr = pyodide.runPython("model.get_row_detail(js_sheet, js_row_idx)");
      self.postMessage({ id, ok: true, data: JSON.parse(resStr) });
    } else if (type === "SIMULATE") {
      pyodide.globals.set("js_shocks", JSON.stringify(payload.shocks));
      const resStr = pyodide.runPython("model.run_simulation(js_shocks)");
      self.postMessage({ id, ok: true, data: JSON.parse(resStr) });
    }
  } catch (err) {
    self.postMessage({ id, ok: false, error: err.message || String(err) });
  }
};
