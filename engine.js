// Allegro: runs the team's Excel models in the browser with HyperFormula.
// Input: JSON exported from the .xlsx (formulas, cached values, defined names, tables).
(function (root) {
  const HFlib = root.HyperFormula || (typeof require !== 'undefined' ? require('hyperformula') : null);
  const { HyperFormula, FunctionPlugin, FunctionArgumentType } = HFlib;
  class Extra extends FunctionPlugin {
    N(ast, st) { return this.runFunction(ast.args, st, this.metadata('N'), v => typeof v === 'number' ? v : (v === true ? 1 : 0)); }
    FMTK(ast, st) { return this.runFunction(ast.args, st, this.metadata('FMTK'), (x, d, pre) => (x < 0 ? '-' : '') + pre + Math.abs(x).toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d })); }
    VALUE(ast, st) { return this.runFunction(ast.args, st, this.metadata('VALUE'), v => { if (typeof v === 'number') return v; const n = Number(String(v ?? '').trim().replace(/,/g, '')); return isNaN(n) ? 0 : n; }); }
    CONCAT(ast, st) { return this.runFunction(ast.args, st, this.metadata('CONCAT'), (...a) => a.map(x => x == null || typeof x === 'symbol' ? '' : String(x)).join('')); }
  }
  Extra.implementedFunctions = {
    N: { method: 'N', parameters: [{ argumentType: FunctionArgumentType.SCALAR }] },
    CONCAT: { method: 'CONCAT', parameters: [{ argumentType: FunctionArgumentType.SCALAR }], repeatLastArgs: 1 },
    FMTK: { method: 'FMTK', parameters: [{ argumentType: FunctionArgumentType.NUMBER }, { argumentType: FunctionArgumentType.NUMBER }, { argumentType: FunctionArgumentType.STRING }] },
    VALUE: { method: 'VALUE', parameters: [{ argumentType: FunctionArgumentType.SCALAR }] },
  };
  try { HyperFormula.registerFunctionPlugin(Extra, { enGB: { N: 'N', CONCAT: 'CONCAT', VALUE: 'VALUE', FMTK: 'FMTK' } }); } catch (e) { /* already registered */ }

  const col2n = s => s.replace(/\$/g, '').split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const n2col = n => { let s = ''; n++; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };

  // Apply fn only outside string literals
  function outsideStrings(f, fn) {
    return f.split(/("(?:[^"]|"")*")/).map((p, i) => i % 2 ? p : fn(p)).join('');
  }
  // Rewrite calls of a function, given its top-level argument list (string-aware)
  function rewriteCalls(f, name, fn) {
    const re = new RegExp('(^|[^A-Za-z0-9_.])' + name + '\\(', 'g'); let out = '', last = 0, m;
    while ((m = re.exec(f))) {
      const start = m.index + m[1].length, open = re.lastIndex - 1; let depth = 0, i = open, inS = false; const args = []; let a0 = open + 1;
      for (; i < f.length; i++) {
        const ch = f[i];
        if (ch === '"') inS = !inS;
        if (inS) continue;
        if (ch === '(' || ch === '{') depth++;
        else if (ch === ')' || ch === '}') { depth--; if (depth === 0) { args.push(f.slice(a0, i)); break; } }
        else if (ch === ',' && depth === 1) { args.push(f.slice(a0, i)); a0 = i + 1; }
      }
      if (i >= f.length) break;
      const inner = args.map(a => rewriteCalls(a, name, fn));
      const rep = fn(inner);
      out += f.slice(last, start) + (rep == null ? name + '(' + inner.join(',') + ')' : rep); last = i + 1; re.lastIndex = i + 1;
    }
    return out + f.slice(last);
  }
  const oneRow = r => { const m = r.trim().match(/^(?:'[^']+'!|[A-Za-z_][\w.]*!)?\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)$/); return m && m[1] === m[2]; };
  function makeFix(model) {
    const names = Object.keys(model.names || {}).sort((a, b) => b.length - a.length);
    const tables = model.tables || {};
    const esc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const nameRes = names.map(n => {
      let ref = String(model.names[n]).replace(/^=/, '');
      return [new RegExp('(^|[^\\w.!\'])' + esc(n) + '(?![\\w(!])', 'g'), ref];
    });
    return function fix(f, row, sheet) {
      // structured table references: Table[...]; row = 0-based row of the formula cell
      f = f.replace(/([A-Za-z_][\w.]*)\[((?:[^\[\]]|\[[^\]]*\])*)\]/g, (m, t, inner) => {
        const T = tables[t]; if (!T) return m;
        const parts = /\[/.test(inner) ? [...inner.matchAll(/\[([^\]]*)\]/g)].map(x => x[1].trim()) : [inner.trim()];
        let spec = '#Data', cols = [];
        for (const p of parts) { if (p.startsWith('#')) spec = p; else if (p) cols.push(p); }
        const colIdx = cols.map(c => T.cols.indexOf(c.replace(/'(.)/g, '$1')));
        if (colIdx.some(i => i < 0)) return m;
        let c0 = T.c0, c1 = T.c0 + T.cols.length - 1;
        if (colIdx.length) { c0 = T.c0 + colIdx[0]; c1 = T.c0 + colIdx[colIdx.length - 1]; }
        // totals row: from the export (tr) or, for older exports, a last row labelled Total
        const tr = T.tr != null ? T.tr : (/^totals?$/i.test(String(((model.sheets[T.sheet] || [])[T.r1] || [])[T.c0] ?? '').trim()) ? 1 : 0);
        let r0 = T.r0 + 1, r1 = T.r1 - tr; // data rows (0-based); header at T.r0
        if (spec === '#Headers') { if (colIdx.length === 1) return `"${cols[0]}"`; r0 = r1 = T.r0; }
        else if (spec === '#Totals') { if (!tr) return m; r0 = r1 = T.r1; }
        else if (spec === '#All') { r0 = T.r0; r1 = T.r1; }
        else if (spec === '#This Row') { if (row == null) return m; r0 = r1 = row; }
        const sh = T.sheet === sheet && spec === '#This Row' ? '' : `'${T.sheet}'!`;
        const a = `$${n2col(c0)}$${r0 + 1}`, b = `$${n2col(c1)}$${r1 + 1}`;
        return sh + (a === b ? a : a + ':' + (sh ? '' : '') + b);
      });
      f = outsideStrings(f, p => {
        for (const [re, ref] of nameRes) p = p.replace(re, (m, a) => a + ref);
        p = p.replace(/COLUMN\((\$?([A-Z]+)\$?\d+):\$?([A-Z]+)\$?\d+\)-COLUMN\(\1\)\+1/g, (m, a, c1, c2) => {
          const n = col2n(c2) - col2n(c1) + 1; return '{' + Array.from({ length: n }, (_, i) => i + 1).join(',') + '}';
        });
        p = p.replace(/\b_xlfn\./g, '').replace(/\b_xlws\./g, '');
        p = p.replace(/\bTRUE\b(?!\()/g, 'TRUE()').replace(/\bFALSE\b(?!\()/g, 'FALSE()');
        return p;
      });
      f = rewriteCalls(f, 'TEXT', a => { const m = a.length === 2 && /^"(\$?)#,##0(?:\.(0+))?"$/.exec(a[1].trim()); return m ? `FMTK(${a[0]},${m[2] ? m[2].length : 0},"${m[1]}")` : null; });
      f = rewriteCalls(f, 'TEXT', a => { const m = a.length === 2 && /^"([^"]*)%"$/.exec(a[1].trim()); return m ? `(TEXT((${a[0]})*100,"${m[1]}")&"%")` : null; });
      f = rewriteCalls(f, 'INDEX', a => a.length === 2 && oneRow(a[0]) ? `INDEX(${a[0]},1,${a[1]})` : null);
      f = rewriteCalls(f, 'VLOOKUP', a => a.length === 3 ? `IFERROR(VLOOKUP(${a.join(',')},FALSE()),VLOOKUP(${a.join(',')},TRUE()))` : null);
      f = rewriteCalls(f, 'HLOOKUP', a => a.length === 3 ? `IFERROR(HLOOKUP(${a.join(',')},FALSE()),HLOOKUP(${a.join(',')},TRUE()))` : null);
      // SUMIFS/COUNTIFS with plain cell-reference criteria: HyperFormula rejects some text criteria (e.g. "a|b")
      const cellRef = x => /^\s*(?:'[^']+'!|[A-Za-z_][\w.]*!)?\$?[A-Z]+\$?\d+\s*$/.test(x);
      f = rewriteCalls(f, 'SUMIFS', a => { if (a.length < 3 || a.length % 2 === 0) return null; const pairs = []; for (let i = 1; i < a.length; i += 2) { if (!cellRef(a[i + 1])) return null; pairs.push(`(${a[i]}=${a[i + 1]})`); } return `SUMPRODUCT(${a[0]}*${pairs.join('*')})`; });
      f = rewriteCalls(f, 'COUNTIFS', a => { if (a.length < 2 || a.length % 2) return null; const pairs = []; for (let i = 0; i < a.length; i += 2) { if (!cellRef(a[i + 1])) return null; pairs.push(`(${a[i]}=${a[i + 1]})`); } return `SUMPRODUCT(${pairs.join('*')})`; });
      return f.replace(/(COUNTIFS?|SUMIFS?|AVERAGEIFS?)\(([^()]*?),"([^"=<>][^"]*[<>][^"]*)"/g, (m, fn, a, s) => `${fn}(${a},"=${s}"`);
    };
  }
  function build(model) {
    const fix = makeFix(model);
    const sheets = {};
    for (const [n, rows] of Object.entries(model.sheets)) {
      sheets[n] = rows.length ? rows.map((r, ri) => r.map(v => typeof v === 'string' && v.startsWith('=') ? '=' + fix(v.slice(1), ri, n) : v)) : [[]];
    }
    const hf = HyperFormula.buildFromSheets(sheets, { licenseKey: 'gpl-v3', useArrayArithmetic: true, smartRounding: false });
    return { hf, sheets };
  }
  function addr(hf, ref) { // "Sheet!B12" -> address
    const i = ref.lastIndexOf('!'); const s = ref.slice(0, i).replace(/^'|'$/g, ''), a = ref.slice(i + 1).replace(/\$/g, '');
    const m = a.match(/^([A-Z]+)(\d+)$/); return { sheet: hf.getSheetId(s), col: col2n(m[1]), row: +m[2] - 1 };
  }
  root.AllegroEngine = { build, addr, col2n, n2col };
  if (typeof module !== 'undefined') module.exports = root.AllegroEngine;
})(typeof window !== 'undefined' ? window : globalThis);
