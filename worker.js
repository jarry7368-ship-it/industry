// 별도 작업 공간(Web Worker)에서 Pyodide(브라우저용 Python)를 실행한다.
// 화면이 멈추지 않도록 무거운 계산은 모두 여기서 처리한다.
const BASE = 'https://cdn.jsdelivr.net/pyodide/v0.27.7/full/';
let py = null;
let chain = Promise.resolve();

async function boot() {
  if (py) return;
  postMessage({ type: 'status', text: 'Python 실행 환경(Pyodide) 준비 중… 처음 한 번만 10~30초 걸립니다.' });
  importScripts(BASE + 'pyodide.js');
  py = await loadPyodide({ indexURL: BASE });
  await py.loadPackage(['numpy', 'micropip']);
  await py.runPythonAsync("import micropip\nawait micropip.install('openpyxl==3.1.5')");
  const res = await fetch('./model.py');
  if (!res.ok) throw Error('model.py를 불러올 수 없습니다.');
  await py.runPythonAsync(await res.text());
}

// 허용된 Python 함수만 호출 (문자열 인자 1개 또는 없음)
const FUNCS = new Set(['explore', 'structure', 'simulate', 'linkages', 'price', 'demand_items', 'use', 'loaded', 'compare', 'info', 'item_shock', 'ranking', 'supply_risk']);

async function handle({ id, type, payload }) {
  try {
    await boot();
    let result;
    if (type === 'load') {
      postMessage({ type: 'status', text: (payload.name || payload.label) + ' 엑셀 읽기와 계수 검증 중… (기본부문은 30초 이상 걸릴 수 있음)' });
      py.globals.set('raw_input', new Uint8Array(payload.buffer));
      py.globals.set('label_input', payload.label);
      await py.runPythonAsync('raw_bytes = raw_input.to_py()');
      result = await py.runPythonAsync('initialize(raw_bytes, label_input)');
      await py.runPythonAsync('del raw_input, raw_bytes');
    } else if (type === 'call') {
      if (!FUNCS.has(payload.fn)) throw Error('허용되지 않은 함수: ' + payload.fn);
      const args = payload.args || [];
      args.forEach((a, i) => py.globals.set('arg' + i, typeof a === 'string' ? a : JSON.stringify(a)));
      result = py.runPython(payload.fn + '(' + args.map((_, i) => 'arg' + i).join(',') + ')');
    } else {
      throw Error('알 수 없는 요청: ' + type);
    }
    postMessage({ id, ok: true, result: JSON.parse(result) });
  } catch (error) {
    postMessage({ id, ok: false, error: String(error && error.message || error).split('\n').filter(Boolean).slice(-1)[0] });
  }
}

onmessage = e => { chain = chain.then(() => handle(e.data)); };
