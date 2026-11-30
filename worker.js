// Web Worker: 화면이 멈추지 않도록 Pyodide(Python)를 별도 스레드에서 실행한다.
importScripts('https://cdn.jsdelivr.net/pyodide/v0.26.4/full/pyodide.js');

let py = null;
self.pyProgress = (msg) => postMessage({ type: 'progress', msg: String(msg) });

async function fetchBuf(url) {
  const r = await fetch(url);
  if (!r.ok) throw new Error(`${url} 를 불러오지 못했습니다 (HTTP ${r.status})`);
  return new Uint8Array(await r.arrayBuffer());
}

async function init() {
  pyProgress('Python(Pyodide) 환경을 내려받는 중… (처음 한 번만 오래 걸립니다)');
  py = await loadPyodide();
  pyProgress('numpy 설치 중…');
  await py.loadPackage(['numpy', 'micropip']);
  pyProgress('openpyxl 설치 중… (PyPI에서 내려받음)');   // openpyxl 은 Pyodide 기본 패키지가 아니라 micropip 으로 설치
  const mp = py.pyimport('micropip');
  await mp.install(['et_xmlfile', 'openpyxl']);
  py.FS.writeFile('/home/pyodide/model.py', await (await fetch('model.py')).text());
  py.runPython("import sys; sys.path.insert(0, '/home/pyodide')\nimport model, json");
  pyProgress('상품분류·취업계수 자료 읽는 중…');
  py.FS.writeFile('/home/pyodide/classification.xlsx', await fetchBuf('data/classification.xlsx'));
  py.FS.writeFile('/home/pyodide/summary-2023.xlsx', await fetchBuf('data/summary-2023.xlsx'));
  py.runPython("model.load_classification('/home/pyodide/classification.xlsx'); model.load_employment('/home/pyodide/summary-2023.xlsx')");
  return true;
}

function callPy(fn, args) {
  py.globals.set('_fn', fn);
  py.globals.set('_args', JSON.stringify(args));
  return JSON.parse(py.runPython('model.call_json(_fn, _args)'));
}

async function loadLevel(level, bytes) {
  const path = `/home/pyodide/io-${level}.xlsx`;
  py.FS.writeFile(path, bytes);
  py.globals.set('_lv', level); py.globals.set('_path', path);
  const meta = JSON.parse(py.runPython("json.dumps(model.load_io(_lv, _path))"));
  meta.catalog = JSON.parse(py.runPython("json.dumps(model.inspect_workbook(_path))"));
  py.FS.unlink(path);                     // 메모리 절약
  return meta;
}

onmessage = async (e) => {
  const { id, cmd } = e.data;
  try {
    let result;
    if (cmd === 'init') result = await init();
    else if (cmd === 'loadUrl') result = await loadLevel(e.data.level, await fetchBuf(e.data.url));
    else if (cmd === 'loadBuffer') result = await loadLevel(e.data.level, new Uint8Array(e.data.buffer));
    else if (cmd === 'call') result = callPy(e.data.fn, e.data.args);
    postMessage({ type: 'done', id, result });
  } catch (err) {
    postMessage({ type: 'done', id, error: String(err && err.message || err) });
  }
};
