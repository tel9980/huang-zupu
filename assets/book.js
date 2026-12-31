/* 表格导入 + 成册预览（v15.40）：独立加载，不污染主文件体积 */
/* ============ 一、Excel / CSV 表格导入 ============ */
function impIsOpen(){ return document.getElementById('__impModal').classList.contains('open'); }
let impState = null;

/* 列名同义词：表头统一去空格/下划线/全角冒号/括号说明后匹配 */
const IMP_ALIASES = {
  name:    ['姓名', '名字', '讳', '谱名', '名讳', '成员', 'name'],
  parent:  ['父', '父亲', '父名', '父姓名', '父亲姓名', '父讳', 'parent', 'father'],
  id:      ['编号', '序号', '成员编号', 'id', 'no'],
  gender:  ['性别', 'gender', 'sex'],
  zi:      ['字', '表字', 'zi'],
  hao:     ['号', '别号', 'hao'],
  branch:  ['房支', '房', '支派', '支', 'branch'],
  birth:   ['生', '生年', '出生', '出生年', '出生日期', '生卒', 'birth'],
  death:   ['卒', '卒年', '逝世', '去世', '死亡', 'death'],
  spouses: ['配偶', '妻', '配', '妻子', '夫人', '婚配', 'spouse', 'spouses'],
  heir:    ['过继', '嗣继', '承继', 'heir'],
  zhi:     ['止', '无传', 'zhi'],
  note:    ['备注', '注', '说明', '事迹', '记', 'note', 'remark']
};
const IMP_FIELDS = [
  ['name', '姓名 *'], ['parent', '父姓名'], ['id', '编号'], ['gender', '性别'],
  ['zi', '字'], ['hao', '号'], ['branch', '房支'], ['birth', '生'],
  ['death', '卒'], ['spouses', '配偶'], ['heir', '过继'], ['zhi', '止'], ['note', '备注']
];
function impNormKey(s){
  return String(s == null ? '' : s).replace(/^\uFEFF/, '').trim()
    .replace(/[（(].*?[）)]/g, '').replace(/[\s_:\：\-]/g, '').toLowerCase();
}
function impGuessField(header){
  const k = impNormKey(header);
  if (!k) return '';
  for (const f of Object.keys(IMP_ALIASES)){
    if (IMP_ALIASES[f].some(a => impNormKey(a) === k)) return f;
  }
  for (const f of Object.keys(IMP_ALIASES)){
    if (IMP_ALIASES[f].some(a => k.includes(impNormKey(a)))) return f;
  }
  return '';
}

/* RFC4180 CSV 解析：引号包裹、双引号转义、逗号/分号/制表符自动识别 */
function impSplitCsv(text, delim){
  const rows = []; let row = [], cell = '', q = false;
  for (let i = 0; i < text.length; i++){
    const ch = text[i];
    if (q){
      if (ch === '"'){
        if (text[i + 1] === '"'){ cell += '"'; i++; }
        else q = false;
      } else cell += ch;
    } else if (ch === '"'){ q = true; }
    else if (ch === delim){ row.push(cell); cell = ''; }
    else if (ch === '\r'){ /* 忽略 */ }
    else if (ch === '\n'){ row.push(cell); rows.push(row); row = []; cell = ''; }
    else cell += ch;
  }
  if (cell || row.length){ row.push(cell); rows.push(row); }
  return rows.filter(r => r.some(c => String(c || '').trim()));
}
function impParseCsv(text){
  const first = String(text).replace(/^\uFEFF/, '').split(/\r?\n/).find(l => l.trim()) || '';
  const counts = [',', '\t', ';'].map(d => ({ d, n: impSplitCsv(first, d)[0].length }));
  const best = counts.slice().sort((a, b) => b.n - a.n)[0];
  return impSplitCsv(String(text).replace(/^\uFEFF/, ''), best.n > 1 ? best.d : ',');
}

/* 简易 XLSX 解析（zip + sharedStrings + 首个工作表 XML），零外部依赖 */
async function impParseXlsx(buf){
  const dv = new DataView(buf);
  let eocd = -1;
  for (let i = dv.byteLength - 22; i >= Math.max(0, dv.byteLength - 65558); i--){
    if (dv.getUint32(i, true) === 0x06054b50){ eocd = i; break; }
  }
  if (eocd < 0) throw new Error('不是有效的 xlsx 文件');
  const n = dv.getUint16(eocd + 10, true), off = dv.getUint32(eocd + 16, true);
  const files = {};
  let p = off;
  for (let i = 0; i < n; i++){
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('xlsx 目录解析失败');
    const method = dv.getUint16(p + 10, true), crc = dv.getUint32(p + 16, true);
    const cs = dv.getUint32(p + 20, true), nl = dv.getUint16(p + 28, true);
    const el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lo = dv.getUint32(p + 42, true);
    const name = new TextDecoder('utf-8').decode(new Uint8Array(buf, p + 46, nl));
    const raw = new Uint8Array(buf, lo + 30, cs);
    let out = null;
    if (method === 0) out = raw;
    else if (method === 8 && typeof DecompressionStream !== 'undefined'){
      try {
        const stream = new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
        out = new Uint8Array(await new Response(stream).arrayBuffer());
      } catch(e){ out = null; }
    }
    if (out){
      let c2 = 0xffffffff;
      for (let j = 0; j < out.length; j++){
        c2 ^= out[j];
        for (let k = 0; k < 8; k++) c2 = (c2 >>> 1) ^ (c2 & 1 ? 0xedb88320 : 0);
      }
      if (((c2 ^ 0xffffffff) >>> 0) === crc) files[name] = out;
    }
    p += 46 + nl + el + cl;
  }
  let shared = [];
  if (files['xl/sharedStrings.xml']){
    const doc = new DOMParser().parseFromString(new TextDecoder('utf-8').decode(files['xl/sharedStrings.xml']), 'application/xml');
    shared = Array.from(doc.getElementsByTagName('si')).map(si =>
      Array.from(si.getElementsByTagName('t')).map(t => t.textContent).join(''));
  }
  const sheetNames = Object.keys(files).filter(k => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k))
    .sort((a, b) => (+a.match(/sheet(\d+)/)[1]) - (+b.match(/sheet(\d+)/)[1]));
  if (!sheetNames.length) throw new Error('xlsx 中没有找到工作表');
  const doc = new DOMParser().parseFromString(new TextDecoder('utf-8').decode(files[sheetNames[0]]), 'application/xml');
  const rows = [];
  Array.from(doc.getElementsByTagName('row')).forEach(r => {
    const cells = [];
    Array.from(r.getElementsByTagName('c')).forEach(c => {
      const t = c.getAttribute('t'), v = c.getElementsByTagName('v')[0];
      let val = '';
      if (t === 'inlineStr') val = Array.from(c.getElementsByTagName('t')).map(x => x.textContent).join('');
      else if (v) val = t === 's' ? (shared[+v.textContent] || '') : v.textContent;
      const ref = c.getAttribute('r') || '', col = ref.match(/^([A-Z]+)/);
      if (col){
        let idx = 0;
        for (let i = 0; i < col[1].length; i++) idx = idx * 26 + (col[1].charCodeAt(i) - 64);
        while (cells.length < idx - 1) cells.push('');
      }
      cells.push(val);
    });
    if (cells.some(x => String(x || '').trim())) rows.push(cells);
  });
  return rows;
}

function impParseHeir(v){
  const s = String(v || '').trim();
  if (!s) return '';
  if (/兼祧/.test(s)) return 'jian';
  if (/嗣子|过继给|过继入|入嗣/.test(s)) return 'in';
  if (/嗣出|出继/.test(s)) return 'out';
  if (/^(是|1|true|无传|y|√)$/i.test(s)) return 'in';
  return '';
}
function impParseZhi(v){ return /^(是|1|true|无传|y|√|止)$/i.test(String(v || '').trim()); }
function impNameKey(s){ return impNormKey(String(s || '').replace(/[（(].*?[）)]/g, '')); }

function impBuildPreview(rows, fileName){
  if (!rows.length) throw new Error('表格是空的，没有数据行');
  const headers = rows[0].map((h, i) => String(h || '').trim() || '第' + (i + 1) + '列');
  const map = {};
  headers.forEach((h, i) => {
    const f = impGuessField(h);
    if (f && map[f] == null) map[f] = i;
  });
  return { headers, rows: rows.slice(1), map, fileName: fileName || '表格' };
}

/* 校验并组装树：返回 {root, errors, warnings, count, fileName} */
function impBuildTree(prev){
  const { headers, rows, map, fileName } = prev;
  if (map.name == null) throw new Error('没有识别到「姓名」列，请在「字段对应」里手动选一下');
  const errs = [], warns = [], byId = new Map(), byName = new Map();
  const nodes = [];
  const get = (r, f) => map[f] == null ? '' : String(r[map[f]] == null ? '' : r[map[f]]).trim();
  rows.forEach((r, idx) => {
    const ln = idx + 2;
    const name = get(r, 'name');
    if (!name){ errs.push('第 ' + ln + ' 行：姓名为空'); return; }
    const id = get(r, 'id') || ('t' + idx + '_' + name);
    if (byId.has(id)){ errs.push('第 ' + ln + ' 行：编号「' + id + '」重复'); return; }
    const n = {
      id, name, spouses: [], children: [], expanded: true,
      gender: /^(女|female|f)$/i.test(get(r, 'gender')) ? 'f' : '',
      zi: get(r, 'zi'), hao: get(r, 'hao'), branch: get(r, 'branch'),
      birth: get(r, 'birth'), death: get(r, 'death'),
      heir: impParseHeir(get(r, 'heir')), zhi: impParseZhi(get(r, 'zhi')),
      note: get(r, 'note'), _parent: get(r, 'parent'), _ln: ln
    };
    const sp = get(r, 'spouses');
    if (sp) n.spouses = sp.split(/[、,，;；\/]+/).map(s => s.trim()).filter(Boolean);
    nodes.push(n); byId.set(id, n);
    const nk = impNameKey(name);
    if (!byName.has(nk)) byName.set(nk, []);
    byName.get(nk).push(n);
  });
  /* 父名解析：优先按编号，其次按姓名（同名歧义则报明确提示） */
  nodes.forEach(n => {
    const p = n._parent;
    if (!p) return;
    let par = byId.get(p);
    if (!par){
      const cand = byName.get(impNameKey(p)) || [];
      if (cand.length === 1) par = cand[0];
      else if (cand.length > 1) errs.push('第 ' + n._ln + ' 行：父名「' + p + '」匹配到 ' + cand.length + ' 人，请改用「编号」列指定父亲');
    }
    if (!par){ errs.push('第 ' + n._ln + ' 行：找不到父亲「' + p + '」（父亲须也在表中，且排在前面）'); return; }
    if (par === n){ errs.push('第 ' + n._ln + ' 行：父亲不能是自己'); return; }
    par.children.push(n);
    n._parentObj = par;
  });
  /* 环检测：沿父指针回溯 */
  const done = new Set();
  nodes.forEach(start => {
    const path = [], inPath = new Set();
    let cur = start;
    while (cur && !done.has(cur.id)){
      if (inPath.has(cur.id)){
        errs.push('第 ' + start._ln + ' 行：父子关系成环（' + path.concat(cur).map(x => x.name).join(' → ') + '）');
        break;
      }
      inPath.add(cur.id); path.push(cur);
      cur = cur._parentObj;
    }
    path.forEach(x => done.add(x.id));
  });
  const top = nodes.filter(n => !n._parent);
  const orphanParent = nodes.filter(n => n._parent && !n._parentObj);
  if (orphanParent.length) errs.push('有 ' + orphanParent.length + ' 行因父亲未找到而无法入树，请修正后再导入');
  if (!top.length && nodes.length) errs.push('没有第一代（父姓名为空）的成员：请留空至少一人的父姓名作为始祖');
  if (top.length > 1) warns.push('有 ' + top.length + ' 位始祖（父姓名为空）：将作为并列第一代载入');
  nodes.forEach(n => { delete n._parent; delete n._ln; delete n._parentObj; });
  const root = migrate({
    id: 'root', name: clanOf().ming || '家族族谱', spouses: [], expanded: true,
    children: top, clan: Object.assign({}, clanOf()),
    zibei: Array.isArray(treeData.zibei) ? treeData.zibei.slice() : []
  });
  return { root, errors: errs, warnings: warns, count: nodes.length, fileName };
}

function toast(msg){
  const el = document.getElementById('__toast');
  if (!el) return;
  el.textContent = msg;
  el.style.opacity = '1';
  clearTimeout(window._toastT);
  window._toastT = setTimeout(() => { el.style.opacity = '0'; }, 2600);
}
function openImportModal(){
  if (IS_XHS){ toast('小工具内不支持表格导入：请使用电脑网页版'); return; }
  closeMenu();
  impState = null;
  const m = document.getElementById('__impModal');
  document.getElementById('__impChoose').value = '';
  document.getElementById('__impHead').textContent = '选择 Excel / CSV 文件';
  document.getElementById('__impFileInfo').textContent = '';
  document.getElementById('__impPreview').innerHTML = '<p class="imp-hint">支持 .xlsx / .csv / .tsv（UTF-8，Excel 另存为 CSV 时选「CSV UTF-8」）。</p>';
  document.getElementById('__impOk').disabled = true;
  m.classList.add('open');
}
function closeImportModal(){ document.getElementById('__impModal').classList.remove('open'); }
function impTemplate(){
  const csv = '\uFEFF姓名,父姓名,编号,性别,字,号,房支,生,卒,配偶,过继,止,备注\n'
    + '黄启元,,1,男,启元,,长房,1850,1920,李氏,,,始迁祖\n'
    + '黄发祥,黄启元,2,男,发祥,,长房,1880,1945,王氏;陈氏,,,长子\n'
    + '黄昌盛,黄发祥,3,男,昌盛,,长房,1910,1990,刘氏,,,\n'
    + '黄启发,,4,男,启发,,二房,1860,1930,张氏,,,二房始祖\n'
    + '黄发荣,黄启发,5,女,发荣,,二房,1892,1975,赵氏,,,女子入谱示例\n';
  download('族谱导入模板.csv', csv, 'text/csv;charset=utf-8');
  toast('模板已下载：填好后在「表格导入」里选它即可预览');
}
function impRenderMap(){
  if (!impState) return;
  const sel = IMP_FIELDS.map(([f, label]) =>
    '<label>' + label + '<select data-imp-field="' + f + '"><option value="">— 不导入 —</option>'
    + impState.headers.map((h, i) => '<option value="' + i + '"' + (impState.map[f] === i ? ' selected' : '') + '>' + esc(h) + '</option>').join('')
    + '</select></label>').join('');
  document.getElementById('__impMap').innerHTML = sel;
  document.getElementById('__impMap').querySelectorAll('select').forEach(s => {
    s.addEventListener('change', () => {
      const f = s.dataset.impField, v = s.value;
      Object.keys(impState.map).forEach(k => { if (impState.map[k] === +v) delete impState.map[k]; });
      if (v === '') delete impState.map[f]; else impState.map[f] = +v;
      impRenderPreview();
    });
  });
}
function impRenderPreview(){
  if (!impState) return;
  let built;
  try { built = impBuildTree(impState); }
  catch(e){ document.getElementById('__impPreview').innerHTML = '<p class="imp-err">' + esc(e.message) + '</p>'; document.getElementById('__impOk').disabled = true; return; }
  const hdr = impState.headers.map(h => '<th>' + esc(h) + '</th>').join('');
  const sample = impState.rows.slice(0, 6).map(r =>
    '<tr>' + impState.headers.map((_, i) => '<td>' + esc(String(r[i] == null ? '' : r[i])) + '</td>').join('') + '</tr>').join('');
  function walkSample(n, d, lim){
    if (lim.n > 20) return '';
    lim.n++;
    let s = '<div class="imp-tline" style="padding-left:' + (d * 16) + 'px">' + esc(n.name)
      + (n.spouses.length ? ' <span>配 ' + esc(n.spouses.join('、')) + '</span>' : '')
      + (n.branch ? ' <span>[' + esc(n.branch) + ']</span>' : '')
      + (n.birth || n.death ? ' <span>' + esc([n.birth, n.death].filter(Boolean).join('–')) + '</span>' : '')
      + '</div>';
    n.children.forEach(c => { s += walkSample(c, d + 1, lim); });
    return s;
  }
  const treeSample = walkSample(built.root, 0, { n: 0 });
  let html = '<div class="imp-sum">共 <b>' + impState.rows.length + '</b> 行数据，将导入 <b>' + built.count + '</b> 人'
    + (built.errors.length ? '，<b class="imp-err">有 ' + built.errors.length + ' 处错误</b>' : '，校验通过')
    + '（表格仅预览前 6 行、世系预览前 20 人；导入前可先「备份到文件」）</div>';
  if (built.errors.length) html += '<ul class="imp-errlist">' + built.errors.slice(0, 20).map(e => '<li>' + esc(e) + '</li>').join('') + '</ul>';
  if (built.warnings.length) html += '<ul class="imp-warnlist">' + built.warnings.map(e => '<li>' + esc(e) + '</li>').join('') + '</ul>';
  html += '<h4>原表预览</h4><div class="imp-scroll"><table class="imp-tbl"><tr>' + hdr + '</tr>' + sample + '</table></div>';
  html += '<h4>将生成的世系</h4><div class="imp-scroll imp-tree">' + treeSample + '</div>';
  document.getElementById('__impPreview').innerHTML = html;
  document.getElementById('__impOk').disabled = built.errors.length > 0 || built.count === 0;
  impState.built = built;
}
function impHandleFile(file){
  if (!file) return Promise.resolve();
  return (async () => {
    try {
      let rows;
    if (/\.xlsx$/i.test(file.name)) rows = await impParseXlsx(await file.arrayBuffer());
    else rows = impParseCsv(await file.text());
    impState = impBuildPreview(rows, file.name);
    document.getElementById('__impHead').textContent = '字段对应与预览 · ' + file.name;
    document.getElementById('__impFileInfo').textContent = '识别到 ' + impState.headers.length + ' 列、' + impState.rows.length + ' 行；带 * 为必填';
    impRenderMap();
    impRenderPreview();
  } catch(e){
    document.getElementById('__impPreview').innerHTML = '<p class="imp-err">读取失败：' + esc(e.message) + '</p>';
    document.getElementById('__impOk').disabled = true;
    toast('表格读取失败：' + e.message);
    }
  })();
}
function impCommit(){
  if (!impState || !impState.built || impState.built.errors.length) return;
  const go = () => {
    pushHistory('import-table');
    treeData = impState.built.root;
    selectedId = null;
    closeImportModal();
    render();
    fitToScreen();
    toast('已从「' + impState.fileName + '」导入 ' + impState.built.count + ' 人，数据已自动保存（Ctrl+Z 可撤销）');
  };
  if (nodeCount(treeData) === 0){ go(); return; }
  uiConfirm('表格导入会替换当前族谱（' + nodeCount(treeData) + ' 人），误操作可 Ctrl+Z 撤销；建议先「备份到文件」。\n继续导入 ' + impState.built.count + ' 人吗？').then(yes => { if (yes) go(); });
}

/* ============ 二、成册预览（封面 / 谱序 / 凡例 / 目录 / 五世一表 / A4 分页 / 页码） ============ */
let bkIsOpen = false;
function bkIsOpenFn(){ return bkIsOpen; }
const BK_TH = '<th>世次</th><th>辈序</th><th>讳</th><th>字</th><th>号</th><th>房支</th><th>行第</th><th>生</th><th>卒</th><th>配偶</th><th>子女</th><th>记</th>';
const BK_SHEET_W = 703, BK_SHEET_H = 1032, BK_FOOT_H = 34;   /* A4 12mm 页边距 ≈ 186×273mm @96dpi */

function bkCollectData(){
  const GENSX = LAST_GENS.size ? LAST_GENS : computeGenerations();
  const ranks = new Map();
  (function rk(n){
    if (n.children && n.children.length > 1){
      const known = n.children.filter(c => parseYear(c.birth));
      const unknown = n.children.filter(c => !parseYear(c.birth));
      known.slice().sort((a, b) => parseYear(a.birth) - parseYear(b.birth)).concat(unknown)
        .forEach((c, i) => { ranks.set(c.id, i); });
    }
    if (n.children) n.children.forEach(rk);
  })(treeData);
  const rows = [];
  (function w(n){
    if (n.id !== 'root'){
      const g = GENSX.get(n.id);
      rows.push({
        gen: g ? g.gen : null, zi: g ? zibeiLabel(g, true) : '',
        name: n.name || '', ziname: n.zi || '', hao: n.hao || '',
        branch: (n.branch || '').trim(), gender: n.gender,
        rank: ranks.has(n.id) ? rankWord(ranks.get(n.id)) : '',
        birth: (n.birth || '').trim(), death: (n.death || '').trim(),
        spouses: spousesText(n),
        kids: (n.children || []).map(c => dispName(c.name) + (c.gender === 'f' ? '（女）' : '')).join('、'),
        heir: n.heir === 'in' ? '嗣子' : n.heir === 'out' ? '嗣出' : n.heir === 'jian' ? '兼祧' : '',
        zhi: !!n.zhi, note: n.note || ''
      });
    }
    if (n.children) n.children.forEach(w);
  })(treeData);
  const groups = new Map();
  rows.forEach(r => {
    const s = r.gen;
    const gi = s === null ? Infinity : s <= 0 ? -1 : Math.floor((s - 1) / 5);
    if (!groups.has(gi)) groups.set(gi, []);
    groups.get(gi).push(r);
  });
  const keys = Array.from(groups.keys()).sort((a, b) => a - b);
  const groupLabels = new Map();
  keys.forEach(gi => {
    const list = groups.get(gi);
    if (gi === Infinity) groupLabels.set(gi, '未定世次');
    else if (gi < 0){
      const gens = list.map(r => r.gen);
      groupLabels.set(gi, genRangeLabel(Math.min(...gens), Math.max(...gens)));
    } else groupLabels.set(gi, '第' + numToCn(gi * 5 + 1) + '世至第' + numToCn(gi * 5 + 5) + '世');
  });
  return { rows, groups, keys, groupLabels };
}
function bkRowHtml(r){
  const ji = [r.heir, r.zhi ? '止' : '', r.note].filter(Boolean).join('；');
  return '<tr><td class="c">' + (r.gen !== null ? esc(genReportLabel(r.gen)) : '—') + '</td>'
    + '<td class="c">' + esc(r.zi) + '</td>'
    + '<td><b>' + esc(dispName(r.name)) + '</b>' + (r.gender === 'f' ? '（女）' : '') + '</td>'
    + '<td>' + esc(r.ziname) + '</td><td>' + esc(r.hao) + '</td><td>' + esc(r.branch) + '</td>'
    + '<td class="c">' + esc(r.rank) + '</td><td class="c">' + esc(r.birth) + '</td><td class="c">' + esc(r.death) + '</td>'
    + '<td>' + esc(r.spouses) + '</td><td>' + esc(r.kids) + '</td><td>' + esc(ji) + '</td></tr>';
}
function bkPre(s){ return '<div class="bk-pre">' + esc(s) + '</div>'; }
function bkSections(data, tocHtml){
  const c = clanOf(), title = puTitle();
  const d = new Date(), pad = n => String(n).padStart(2, '0');
  const today = d.getFullYear() + '年' + pad(d.getMonth() + 1) + '月' + pad(d.getDate()) + '日';
  const secs = [];
  secs.push({ kind: 'cover', html: '<div class="bk-cover-inner">'
    + '<div class="bk-cover-top">' + esc(c.tang || '') + '</div>'
    + '<h1>' + esc(c.ming || '家族族谱') + '</h1>'
    + '<div class="bk-cover-rule"></div><div class="bk-cover-sub">欧式世系录 · 五世一表</div>'
    + '<div class="bk-cover-meta">' + esc(title) + '<br>成册于 ' + today + ' · 共 ' + data.rows.length + ' 人</div></div>' });
  let xu = '';
  if (c.chain)   xu += '<h2>源流世系</h2>' + bkPre(c.chain);
  if (c.yuanzu)  xu += '<h2>先祖</h2>' + bkPre(c.yuanzu);
  if (c.shizu)   xu += '<h2>始祖记</h2>' + bkPre(c.shizu);
  if (c.qianzu)  xu += '<h2>' + esc(c.qianzu.split('：')[0] || '始迁祖') + '</h2>' + bkPre(c.qianzu.split('：').slice(1).join('：'));
  if (c.origin)  xu += '<h2>家族来源 · 谱序</h2>' + bkPre(c.origin);
  if (xu) secs.push({ kind: 'prose', html: xu });
  let fan = '<h2>凡例</h2><div class="bk-pre">'
    + '一、本谱依欧式五世一表编排，每五世为一表，表内按世次顺列，父子相承；表首标「第某世至第某世」，以便检阅。\n'
    + '二、讳下注字、号、房支、生卒、配偶、子女及行第；生卒只知年份者录年份，详者并录月日。\n'
    + '三、女子入谱，名后加「（女）」；配偶以「、」分列，元配、继室依录入先后为序。\n'
    + '四、嗣子标「嗣子」、出继标「嗣出」、兼祧标「兼祧」；无传者标「止」。\n'
    + '五、字辈依本谱字辈表核对，辈序仅作印证，世次以父子相承为准。\n'
    + (Array.isArray(treeData.zibei) && treeData.zibei.length ? '六、字辈表：' + esc(treeData.zibei.join(' ')) : '')
    + '</div>';
  if (c.zuxun)  fan += '<h2>祖训</h2>' + bkPre(c.zuxun);
  if (c.zgui)   fan += '<h2>族规</h2>' + bkPre(c.zgui);
  if (c.events) fan += '<h2>家族大事记</h2>' + bkPre(c.events);
  secs.push({ kind: 'prose', html: fan });
  secs.push({ kind: 'toc', html: tocHtml });
  data.keys.forEach(gi => {
    secs.push({
      kind: 'table', key: gi, label: data.groupLabels.get(gi),
      html: '<h2>' + esc(data.groupLabels.get(gi)) + '</h2>',
      rows: data.groups.get(gi).map(bkRowHtml)
    });
  });
  return secs;
}
function bkTocHtml(data, pageOf){
  const c = clanOf(), keys = data.keys;
  let li = '<li><span>谱序 · 源流</span><i></i>' + (pageOf('xu') || '—') + '</li>'
    + '<li><span>凡例 · 祖训 · 族规 · 大事记</span><i></i>' + (pageOf('fan') || '—') + '</li>';
  keys.forEach(gi => {
    li += '<li><span>' + esc(data.groupLabels.get(gi)) + '</span><i></i>' + (pageOf('tbl:' + gi) || '—') + '</li>';
  });
  return '<h2>目录</h2><ol class="bk-toc">' + li + '</ol>';
}
/* 把各节装进固定 A4 高度的「纸页」，实测高度自动分页，页脚标真实页码 */
function bkPaginate(secs){
  const holder = document.createElement('div');
  holder.innerHTML = '<div class="bk-document"></div>';
  const doc = holder.firstChild;
  holder.style.cssText = 'position:fixed;left:-99999px;top:0;width:820px;visibility:hidden;pointer-events:none';
  document.body.appendChild(holder);
  const done = () => {
    const total = sheets.length;
    const title = puTitle();
    sheets.forEach((s, i) => {
      s.querySelector('.bk-sheet-foot').innerHTML = '<span>' + esc(title) + '</span><span>第 ' + (i + 1) + ' 页 / 共 ' + total + ' 页</span>';
    });
    holder.remove();
    return { sheets, pageStart };
  };
  const sheets = [];
  let cur = null;
  const budget = BK_SHEET_H - BK_FOOT_H - 36;   /* 减去 .bk-sheet 上内边距 36px */
  const newSheet = () => {
    cur = document.createElement('div');
    cur.className = 'bk-sheet';
    cur.innerHTML = '<div class="bk-sheet-body"></div><div class="bk-sheet-foot"></div>';
    sheets.push(cur);
    doc.appendChild(cur);
    return cur.querySelector('.bk-sheet-body');
  };
  const bodyOf = () => cur ? cur.querySelector('.bk-sheet-body') : newSheet();
  const pageStart = {};   /* 逻辑节 -> 起始页码（1 起） */
  const fits = body => {
    if (body.scrollHeight <= budget) return true;
    /* 最后一行若是空白换行，允许 1 行余量避免无谓多一页 */
    const last = body.lastElementChild;
    return !!(last && last.classList.contains('bk-line') && !last.textContent.trim()
      && body.scrollHeight - last.getBoundingClientRect().height <= budget);
  };
  secs.forEach(sec => {
    if (sec.kind === 'cover'){
      const b = newSheet();
      b.innerHTML = sec.html;
      b.classList.add('bk-cover');
      return;
    }
    if (sec.kind === 'prose' || sec.kind === 'toc'){
      const wrap = document.createElement('div');
      wrap.innerHTML = sec.html;
      const units = [];
      Array.from(wrap.children).forEach(el => {
        if (el.classList.contains('bk-pre')){
          String(el.textContent).split('\n').forEach(line => {
            const p = document.createElement('div');
            p.className = 'bk-line';
            p.textContent = line;
            units.push(p);
          });
        } else units.push(el);
      });
    if (sec.kind === 'toc'){
      pageStart.toc = sheets.length + 1;
    } else if (sec.kind === 'prose'){
      const firstH2 = sec.html.match(/<h2>([\s\S]*?)<\/h2>/);
      const tag = firstH2 ? firstH2[1] : '';
      if (tag === '凡例') pageStart.fan = sheets.length + 1;
      else if (!pageStart.xu) pageStart.xu = sheets.length + 1;
    }
      units.forEach(u => {
        const b = bodyOf();
        b.appendChild(u);
        if (!fits(b) && b.children.length > 1){
          b.removeChild(u);
          const nb = newSheet();
          nb.appendChild(u);
        }
      });
      return;
    }
    if (sec.kind === 'table'){
      pageStart['tbl:' + sec.key] = sheets.length + 1;
      let b = bodyOf();
      let tbody = null;
      /* 新表起始：若当前页已有内容，先另起一页，保证「每五世一表」清晰 */
      if (b.children.length){ b = newSheet(); }
      const h = document.createElement('h2');
      h.textContent = sec.label;
      b.appendChild(h);
      sec.rows.forEach((rowHtml, idx) => {
        if (!tbody){
          const tbl = document.createElement('table');
          tbl.className = 'bk-tbl';
          tbl.innerHTML = '<thead><tr>' + BK_TH + '</tr></thead><tbody></tbody>';
          b.appendChild(tbl);
          tbody = tbl.querySelector('tbody');
        }
        const tr = document.createElement('tr');
        tr.innerHTML = rowHtml.replace(/^<tr>|<\/tr>$/g, '');
        tbody.appendChild(tr);
        if (!fits(b)){
          tbody.removeChild(tr);
          if (!tbody.children.length) b.removeChild(b.parentNode);
          b = newSheet();
          const h2 = document.createElement('h2');
          h2.textContent = sec.label + '（续）';
          b.appendChild(h2);
          const tbl2 = document.createElement('table');
          tbl2.className = 'bk-tbl';
          tbl2.innerHTML = '<thead><tr>' + BK_TH + '</tr></thead><tbody></tbody>';
          b.appendChild(tbl2);
          tbody = tbl2.querySelector('tbody');
          tbody.appendChild(tr);
        }
      });
    }
  });
  return done();
}
function bkBuildSheets(){
  const data = bkCollectData();
  let tocHtml = bkTocHtml(data, () => '—');
  let res = bkPaginate(bkSections(data, tocHtml));
  /* 回填目录页码（最多两轮，收敛页码偏移） */
  for (let k = 0; k < 2; k++){
    const next = bkTocHtml(data, key => res.pageStart[key] || '—');
    if (next === tocHtml) break;
    tocHtml = next;
    res = bkPaginate(bkSections(data, tocHtml));
  }
  const wrap = document.createElement('div');
  wrap.innerHTML = '<div class="bk-document"></div>';
  res.sheets.forEach(s => wrap.firstChild.appendChild(s));
  return wrap.innerHTML;
}
function openBookPreview(){
  if (nodeCount(treeData) === 0){ toast('谱里还没有成员，先导入表格或添加成员'); return; }
  closeMenu();
  document.getElementById('__bookBody').innerHTML = bkBuildSheets();
  bkIsOpen = true;
  document.getElementById('__bookModal').classList.add('open');
}
function closeBookPreview(){ bkIsOpen = false; document.getElementById('__bookModal').classList.remove('open'); }
function bkPrint(){
  const area = document.getElementById('printArea');
  area.innerHTML = '<div class="bk-document">' + bkBuildSheets() + '</div>';
  closeBookPreview();
  setTimeout(() => window.print(), 80);
}

/* 自绑定：book.js 在 index.html 主脚本之后加载，绑定此处不与主脚本耦合 */
(function bindBookAndImport(){
  const $ = id => document.getElementById(id);
  const imp = $('__impModal'), book = $('__bookModal');
  if (!imp || !book) return;
  imp.addEventListener('mousedown', e => { if (e.target.id === '__impModal') closeImportModal(); });
  book.addEventListener('mousedown', e => { if (e.target.id === '__bookModal') closeBookPreview(); });
  $('__impCancel').addEventListener('click', closeImportModal);
  $('__impOk').addEventListener('click', impCommit);
  $('__impTplBtn').addEventListener('click', impTemplate);
  window.zpImpChoose = function(inp){ const f = inp.files && inp.files[0]; if (f) Promise.resolve(impHandleFile(f)).finally(() => { inp.value = ''; }); };
  $('__bookClose').addEventListener('click', closeBookPreview);
  $('__bookPrint').addEventListener('click', bkPrint);
})();
