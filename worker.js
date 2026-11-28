// يشغّل quran_compare.py داخل المتصفح عبر Pyodide، بعيدًا عن خيط الواجهة.
importScripts('https://cdn.jsdelivr.net/pyodide/v0.27.7/full/pyodide.js');
let py = null, refPath = '/work/quran-uthmani.txt', refName = 'quran-uthmani.txt';
const post = (type, o = {}, tr = []) => postMessage({ type, ...o }, tr);

const GLUE = `
import sys, json
sys.path.insert(0, '/work')
import quran_compare as qc
def check_ref(p):
    try:
        qc.Ref(p); return ''
    except SystemExit as e:
        return str(e)
def go(job, log):
    j = json.loads(job)
    try:
        ref, results, pms = qc.run_comparison(j['paths'], j['ref'], '/work/report.xlsx',
            include_autoshapes=bool(j['auto']), skip_diacritics=bool(j['skip']),
            column=j['column'] or None, log=log)
        return json.dumps({'ok': True, 'result': qc.summarize(ref, results, pms)}, ensure_ascii=False)
    except SystemExit as e:
        return json.dumps({'ok': False, 'error': str(e)}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({'ok': False, 'error': type(e).__name__ + ': ' + str(e)}, ensure_ascii=False)
`;

async function boot() {
  post('status', { msg: 'تحميل محرك بايثون…' });
  py = await loadPyodide();
  post('status', { msg: 'تثبيت المكتبات (pptx / openpyxl / docx)…' });
  await py.loadPackage(['micropip', 'lxml', 'Pillow']);
  await py.runPythonAsync("import micropip\nawait micropip.install(['python-pptx','openpyxl','python-docx'])");
  post('status', { msg: 'تحميل المرجع…' });
  const [code, ref] = await Promise.all([
    fetch('quran_compare.py').then(r => { if (!r.ok) throw new Error('quran_compare.py'); return r.text(); }),
    fetch('quran-uthmani.txt').then(r => { if (!r.ok) throw new Error('quran-uthmani.txt'); return r.arrayBuffer(); }),
  ]);
  py.FS.mkdirTree('/work/up');
  py.FS.writeFile('/work/quran_compare.py', code);
  py.FS.writeFile(refPath, new Uint8Array(ref));
  py.runPython(GLUE);
  post('ready', { ref_name: refName });
}

function setRef(m) {
  const p = '/work/custom-ref.txt';
  py.FS.writeFile(p, new Uint8Array(m.buf));
  py.globals.set('_p', p);
  const err = py.runPython('check_ref(_p)');
  if (err) { post('refbad', { msg: err }); return; }
  refPath = p; refName = m.name; post('ref', { ref_name: refName });
}

function run(m) {
  const paths = [];
  m.items.forEach((it, i) => {
    const dir = '/work/up/' + i; py.FS.mkdirTree(dir);
    const p = dir + '/' + it.name.replace(/[\\/]/g, '_');
    py.FS.writeFile(p, new Uint8Array(it.buf)); paths.push(p);
  });
  py.globals.set('_job', JSON.stringify({ paths, ref: refPath, skip: m.opts.skip, auto: m.opts.auto, column: m.opts.column }));
  py.globals.set('_log', (s) => post('log', { msg: String(s) }));
  const out = JSON.parse(py.runPython('go(_job, _log)'));
  for (const p of paths) { try { py.FS.unlink(p); } catch (e) {} }
  if (!out.ok) { post('error', { msg: out.error }); return; }
  const rep = py.FS.readFile('/work/report.xlsx');
  post('done', { result: out.result, report: rep }, [rep.buffer]);
}

let chain = boot().catch(e => post('error', { msg: String(e && e.message || e) }));
onmessage = (e) => {
  chain = chain.then(() => {
    if (!py) return;
    try { e.data.type === 'run' ? run(e.data) : e.data.type === 'setref' && setRef(e.data); }
    catch (err) { post('error', { msg: String(err && err.message || err) }); }
  });
};
