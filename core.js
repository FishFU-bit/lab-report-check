/*
 * 实验报告自检助手 —— 演示镜像核心逻辑
 *
 * 本文件是千问办公内 skill 中 check.py / course_check.py 的前端移植版本，
 * 判定顺序、提示文案、容差与计数口径与 Python 版本保持一致，
 * 便于评审对照「线上结果 = 本页结果」。
 *
 * 数值一律用定点十进制（BigInt + 标度）计算，不用浮点数累加，
 * 以免出现 40.2/20 = 2.0100000000000002 之类的显示差异。
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.LabCheck = factory();
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var ARITH = 34;           // 除法中间标度
  var LIMIT = 1000000000;   // |值| 上限，对应 Python 的 1e9

  /* ------------------------------------------------------------------ *
   * 定点小数
   * ------------------------------------------------------------------ */

  function Dec(coef, scale) {
    this.coef = coef;   // BigInt，含符号
    this.scale = scale; // 小数位数，>= 0
  }

  function pow10(n) {
    return 10n ** BigInt(n);
  }

  function parseDec(text) {
    if (typeof text !== 'string') return null;
    var s = text.trim();
    if (!s) return null;
    var m = /^([+-]?)(\d*)(?:\.(\d*))?(?:[eE]([+-]?\d+))?$/.exec(s);
    if (!m) return null;
    var sign = m[1] === '-' ? -1n : 1n;
    var intPart = m[2] || '';
    var fracPart = m[3] || '';
    if (!intPart && !fracPart) return null;
    var digits = (intPart + fracPart) || '0';
    var exp = m[4] ? parseInt(m[4], 10) : 0;
    var value = new Dec(sign * BigInt(digits), fracPart.length - exp);
    if (value.scale < 0) {
      value = new Dec(value.coef * pow10(-value.scale), 0);
    }
    return value;
  }

  function number(text) {
    var v = parseDec(text);
    if (!v) return null;
    var abs = v.coef < 0n ? -v.coef : v.coef;
    // |值| <= 1e9，对应 Python 里的 abs(value) <= Decimal("1e9")
    if (abs > BigInt(LIMIT) * pow10(v.scale)) return null;
    return v;
  }

  function rescaled(v, scale) {
    if (v.scale === scale) return v.coef;
    return v.coef * pow10(scale - v.scale);
  }

  function addDec(a, b) {
    var scale = Math.max(a.scale, b.scale);
    return new Dec(rescaled(a, scale) + rescaled(b, scale), scale);
  }

  function subDec(a, b) {
    var scale = Math.max(a.scale, b.scale);
    return new Dec(rescaled(a, scale) - rescaled(b, scale), scale);
  }

  function mulDec(a, b) {
    return new Dec(a.coef * b.coef, a.scale + b.scale);
  }

  function divRound(num, den) {
    // 四舍六入五成双，对应 decimal 的默认舍入方式
    var negative = (num < 0n) !== (den < 0n);
    var n = num < 0n ? -num : num;
    var d = den < 0n ? -den : den;
    var q = n / d;
    var r = n % d;
    if (r * 2n > d || (r * 2n === d && q % 2n === 1n)) q += 1n;
    return negative ? -q : q;
  }

  function divDec(a, b) {
    if (b.coef === 0n) return null;
    var scale = ARITH + Math.max(0, a.scale - b.scale);
    var exp = scale + b.scale - a.scale; // 恒 >= 0
    return new Dec(divRound(a.coef * pow10(exp), b.coef), scale);
  }

  function isPositive(v) {
    return v.coef > 0n;
  }

  function isIntegral(v) {
    if (v.scale === 0) return true;
    return v.coef % pow10(v.scale) === 0n;
  }

  function cmpDec(a, b) {
    var diff = subDec(a, b);
    return diff.coef < 0n ? -1 : (diff.coef > 0n ? 1 : 0);
  }

  function absOf(v) {
    return new Dec(v.coef < 0n ? -v.coef : v.coef, v.scale);
  }

  function absCompare(a, b) {
    return cmpDec(absOf(a), absOf(b));
  }

  function display(v) {
    var coef = v.coef;
    var scale = v.scale;
    var negative = coef < 0n;
    if (negative) coef = -coef;
    while (scale > 0 && coef % 10n === 0n) {
      coef = coef / 10n;
      scale -= 1;
    }
    var digits = coef.toString();
    if (scale === 0) return (negative ? '-' : '') + digits;
    while (digits.length <= scale) digits = '0' + digits;
    var cut = digits.length - scale;
    return (negative ? '-' : '') + digits.slice(0, cut) + '.' + digits.slice(cut);
  }

  /* ------------------------------------------------------------------ *
   * DOCX（模板表格）与 CSV 解析
   * ------------------------------------------------------------------ */

  var W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  function readZipEntries(bytes) {
    var view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    var size = bytes.byteLength;
    var eocd = -1;
    var floor = Math.max(0, size - 65557);
    for (var i = size - 22; i >= floor; i--) {
      if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('文件不是有效的 DOCX（未找到压缩目录）');
    var count = view.getUint16(eocd + 10, true);
    var cdOffset = view.getUint32(eocd + 16, true);
    var entries = [];
    var p = cdOffset;
    for (var n = 0; n < count; n++) {
      if (view.getUint32(p, true) !== 0x02014b50) break;
      var method = view.getUint16(p + 10, true);
      var compSize = view.getUint32(p + 20, true);
      var rawSize = view.getUint32(p + 24, true);
      var nameLen = view.getUint16(p + 28, true);
      var extraLen = view.getUint16(p + 30, true);
      var commentLen = view.getUint16(p + 32, true);
      var localOffset = view.getUint32(p + 42, true);
      var nameBytes = bytes.subarray(p + 46, p + 46 + nameLen);
      var name = new TextDecoder('utf-8').decode(nameBytes);
      entries.push({
        name: name, method: method, compSize: compSize,
        size: rawSize, offset: localOffset
      });
      p += 46 + nameLen + extraLen + commentLen;
    }
    return { entries: entries, view: view };
  }

  function zipEntryBytes(zip, entry, inflate) {
    var view = zip.view;
    var p = entry.offset;
    if (view.getUint32(p, true) !== 0x04034b50) throw new Error('DOCX 内部结构损坏');
    var nameLen = view.getUint16(p + 26, true);
    var extraLen = view.getUint16(p + 28, true);
    var start = p + 30 + nameLen + extraLen;
    var raw = new Uint8Array(zip.view.buffer, zip.view.byteOffset + start, entry.compSize);
    if (entry.method === 0) return Promise.resolve(raw);
    return Promise.resolve(inflate(raw));
  }

  function textOfElement(el) {
    var out = '';
    var nodes = el.getElementsByTagNameNS(W_NS, 't');
    for (var i = 0; i < nodes.length; i++) out += nodes[i].textContent || '';
    return out;
  }

  function childrenByName(el, localName) {
    var out = [];
    for (var i = 0; i < el.children.length; i++) {
      if (el.children[i].localName === localName) out.push(el.children[i]);
    }
    return out;
  }

  var REPORT_HEADER = ['编号', '报告值', '单位'];

  function rowsFromDocument(doc) {
    var rootEl = doc.documentElement;
    var body = childrenByName(rootEl, 'body')[0];
    if (!body) throw new Error('报告未找到模板中的「编号／报告值／单位」表格');
    var tables = childrenByName(body, 'tbl');
    var result = new Map();
    var found = false;
    for (var ti = 0; ti < tables.length; ti++) {
      var rows = childrenByName(tables[ti], 'tr');
      var recognized = false;
      for (var ri = 0; ri < rows.length; ri++) {
        var cells = childrenByName(rows[ri], 'tc').map(function (tc) {
          return textOfElement(tc).trim();
        });
        if (ri === 0) {
          recognized = cells.length === 3 && cells[0] === REPORT_HEADER[0] &&
            cells[1] === REPORT_HEADER[1] && cells[2] === REPORT_HEADER[2];
          if (recognized) found = true;
          continue;
        }
        if (!recognized) continue;
        if (cells.length !== 3 || !cells[0] || result.has(cells[0])) {
          throw new Error('报告表 ' + (ti + 1) + ' 第 ' + (ri + 1) + ' 行列数或编号无效');
        }
        result.set(cells[0], ['报告表 ' + (ti + 1) + ' 第 ' + (ri + 1) + ' 行', cells[1], cells[2]]);
      }
    }
    if (!found) throw new Error('报告未找到模板中的「编号／报告值／单位」表格');
    return result;
  }

  function parseDocx(bytes, inflate) {
    var zip;
    try {
      zip = readZipEntries(bytes);
    } catch (error) {
      throw new Error('报告不是有效的 DOCX 文件');
    }
    var target = null;
    for (var i = 0; i < zip.entries.length; i++) {
      if (zip.entries[i].name === 'word/document.xml') { target = zip.entries[i]; break; }
    }
    if (!target) throw new Error('报告缺少正文部件，可能不是 Word 文档');
    if (target.size > 5000000) throw new Error('报告正文超过模板解析上限');
    return zipEntryBytes(zip, target, inflate).then(function (raw) {
      var text = new TextDecoder('utf-8').decode(raw);
      var doc = new DOMParser().parseFromString(text, 'application/xml');
      if (doc.getElementsByTagName('parsererror').length) {
        throw new Error('报告正文解析失败');
      }
      return rowsFromDocument(doc);
    });
  }

  function parseCsv(text) {
    var s = text.replace(/^\uFEFF/, '');
    var records = [];
    var field = '';
    var fields = [];
    var inQuotes = false;
    var line = 1;
    var started = false;
    for (var i = 0; i < s.length; i++) {
      var ch = s[i];
      if (inQuotes) {
        if (ch === '"') {
          if (s[i + 1] === '"') { field += '"'; i++; }
          else inQuotes = false;
        } else {
          if (ch === '\n') line++;
          field += ch;
        }
        started = true;
      } else if (ch === '"') {
        inQuotes = true;
        started = true;
      } else if (ch === ',') {
        fields.push(field); field = ''; started = true;
      } else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && s[i + 1] === '\n') i++;
        fields.push(field); field = '';
        if (started || fields.length > 1) {
          records.push({ line: line, cells: fields });
        }
        fields = [];
        started = false;
        line++;
      } else {
        field += ch;
        started = true;
      }
    }
    if (field !== '' || fields.length) {
      fields.push(field);
      records.push({ line: line, cells: fields });
    }
    return records;
  }

  var KINDS = ['配液', '光谱', '标准', '未知'];
  var HEADERS = ['类型', '编号', '值1', '值2', '值3', '值4'];

  function sameHeader(a, b) {
    if (a.length !== b.length) return false;
    for (var i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
    return true;
  }

  function dyeRecords(text) {
    var records = parseCsv(text);
    if (!records.length) throw new Error('原始记录表头与模板不一致');
    if (!sameHeader(records[0].cells, HEADERS)) throw new Error('原始记录表头与模板不一致');
    var map = new Map();
    var order = [];
    for (var i = 1; i < records.length; i++) {
      var rec = records[i];
      var cells = rec.cells;
      if (cells.length !== HEADERS.length) {
        throw new Error('原始记录第 ' + rec.line + ' 行列数与模板不一致');
      }
      var kind = cells[0].trim();
      var key = cells[1].trim();
      var id = kind + '\u0000' + key;
      if (KINDS.indexOf(kind) < 0 || !key || map.has(id)) {
        throw new Error('原始记录第 ' + rec.line + ' 行类型、编号无效或重复');
      }
      var row = { 类型: kind, 编号: key, 值1: cells[2], 值2: cells[3], 值3: cells[4], 值4: cells[5] };
      map.set(id, { line: rec.line, row: row });
      order.push({ kind: kind, key: key, line: rec.line, row: row });
    }
    return { map: map, order: order };
  }

  function courseRecords(text, left, right) {
    var records = parseCsv(text);
    if (!records.length) throw new Error('原始表缺少规则所需列，或含重名列');
    var header = records[0].cells.map(function (c) { return c.trim(); });
    var need = ['编号', left, right];
    for (var i = 0; i < need.length; i++) {
      if (header.indexOf(need[i]) < 0) throw new Error('原始表缺少规则所需列，或含重名列');
    }
    if (new Set(header).size !== header.length) throw new Error('原始表缺少规则所需列，或含重名列');
    var map = new Map();
    for (var r = 1; r < records.length; r++) {
      var rec = records[r];
      if (rec.cells.length !== header.length) {
        throw new Error('记录第 ' + rec.line + ' 行编号为空、重复或列数异常');
      }
      var key = (rec.cells[header.indexOf('编号')] || '').trim();
      if (!key || map.has(key)) {
        throw new Error('记录第 ' + rec.line + ' 行编号为空、重复或列数异常');
      }
      var row = {};
      for (var c = 0; c < header.length; c++) row[header[c]] = rec.cells[c];
      map.set(key, { line: rec.line, row: row });
    }
    return map;
  }

  /* ------------------------------------------------------------------ *
   * 染料化学：分光光度法复核
   * ------------------------------------------------------------------ */

  function checkDye(rawText, report) {
    var raw = dyeRecords(rawText);
    var results = [];

    function add(rule, key, status, evidence, action) {
      results.push([rule, key, status, evidence, action]);
    }

    function compare(rule, key, actual, unit, tolerance, evidence) {
      var entry = report.get(key) || ['报告未列此项', '', ''];
      var location = entry[0];
      var rawUnit = entry[2];
      var value = number(entry[1]);
      var text = location + '。' + evidence;
      if (!value) {
        add(rule, key, '信息不足', text, '填写有效数值，单位为 ' + unit + '。');
        return;
      }
      if (unit === 'mg/L' && rawUnit === 'g/L') {
        value = mulDec(value, new Dec(1000n, 0));
      } else if (rawUnit !== unit) {
        add(rule, key, '需复核', text, '请核对单位，期望 ' + unit + '。');
        return;
      }
      var diff = subDec(value, actual);
      var status = absCompare(diff, tolerance) <= 0 ? '通过' : '需复核';
      add(rule, key, status, text + ' 报告折算值 ' + display(value) + ' ' + unit +
        '，复核值 ' + display(actual) + ' ' + unit + '。',
        status === '需复核' ? '核对报告数值及其下游引用。' : '—');
    }

    var required = new Set(['S1', 'S2', 'S3', 'S4', 'S5']);
    var prepared = new Set();
    raw.order.forEach(function (item) { if (item.kind === '配液') prepared.add(item.key); });

    var reportKeys = Array.from(report.keys()).sort();
    reportKeys.forEach(function (key) {
      if (required.has(key) || prepared.has(key) || key === 'LMAX') return;
      var entry = report.get(key);
      add('编号', key, '需复核', entry[0] + '。原始记录中没有同编号配液行。',
        '核对报告编号或补充对应的原始记录。');
    });

    var pairs = new Set([].concat(Array.from(required), Array.from(prepared)));
    Array.from(pairs).sort().forEach(function (key) {
      var record = raw.map.get('配液\u0000' + key);
      if (!record) {
        add('配液', key, '信息不足', '原始记录缺少 ' + key + ' 配液行。', '补齐实测记录。');
        return;
      }
      var stock = number(record.row['值1']);
      var aliquot = number(record.row['值2']);
      var final = number(record.row['值3']);
      var source = '原始记录第 ' + record.line + ' 行（' + key + '）。';
      var missing = [];
      if (!stock || !isPositive(stock)) missing.push('母液浓度');
      if (!aliquot || !isPositive(aliquot)) missing.push('移取量');
      if (!final || !isPositive(final)) missing.push('定容量');
      if (missing.length) {
        add('配液', key, '信息不足', source, '请补充或核对' + missing.join('、') + '。');
        return;
      }
      if (cmpDec(aliquot, final) > 0) {
        add('配液', key, '需复核', source, '移取量大于定容量，请核对体积与单位。');
        return;
      }
      var expected = mulDec(stock, aliquot);
      expected = divDec(expected, final) || new Dec(0n, 0);
      compare('配液', key, expected, 'mg/L', new Dec(1n, 2),
        source + ' ' + display(stock) + ' × ' + display(aliquot) + ' ÷ ' + display(final) + '。');
    });

    var spectrum = [];
    var incomplete = false;
    raw.order.forEach(function (item) {
      if (item.kind !== '光谱') return;
      var wavelength = number(item.row['值1']);
      var absorbance = number(item.row['值2']);
      if (!wavelength || !absorbance) { incomplete = true; return; }
      var w = wavelength;
      if (cmpDec(w, new Dec(400n, 0)) < 0 || cmpDec(w, new Dec(700n, 0)) > 0) {
        incomplete = true; return;
      }
      if (absorbance.coef < 0n) { incomplete = true; return; }
      spectrum.push({ a: absorbance, w: wavelength, line: item.line });
    });

    var peak = null;
    var duplicate = new Set(spectrum.map(function (s) { return display(s.w); }));
    if (incomplete || spectrum.length < 3 || duplicate.size !== spectrum.length) {
      add('波长', 'LMAX', '信息不足', '光谱至少需要 3 个有效且互异的波长点。',
        '补齐或核对光谱记录。');
    } else {
      var maximum = spectrum[0].a;
      spectrum.forEach(function (s) { if (cmpDec(s.a, maximum) > 0) maximum = s.a; });
      var peaks = spectrum.filter(function (s) { return cmpDec(s.a, maximum) === 0; });
      if (peaks.length !== 1) {
        add('波长', 'LMAX', '信息不足', '原始记录第 ' +
          peaks.map(function (p) { return p.line; }).join('、') + ' 行出现并列最高点。',
          '复查峰区后再确认波长。');
      } else {
        var waves = spectrum.map(function (s) { return s.w; });
        var lowest = waves.reduce(function (a, b) { return absCompare(a, b) <= 0 ? a : b; });
        var highest = waves.reduce(function (a, b) { return absCompare(a, b) >= 0 ? a : b; });
        if (display(peaks[0].w) === display(lowest) || display(peaks[0].w) === display(highest)) {
          add('波长', 'LMAX', '信息不足', '原始记录第 ' + peaks[0].line + ' 行的最高点位于采样边缘。',
            '核对扫描区间，并补充峰区证据。');
        } else {
          peak = peaks[0].w;
          compare('波长', 'LMAX', peak, 'nm', new Dec(0n, 0),
            '原始记录第 ' + peaks[0].line + ' 行为已记录的最高吸光度点。');
        }
      }
    }

    var standards = raw.order.filter(function (item) { return item.kind === '标准'; });
    var measured = new Set(standards.map(function (s) { return s.key; }));
    var missingIds = [];
    new Set([].concat(Array.from(required), Array.from(prepared))).forEach(function (key) {
      if (!measured.has(key)) missingIds.push(key);
    });
    var unmatched = [];
    measured.forEach(function (key) { if (!prepared.has(key)) unmatched.push(key); });
    var unknowns = raw.order.filter(function (item) { return item.kind === '未知'; });

    if (!unknowns.length) {
      add('测定条件', '未知样', '信息不足', '原始记录无未知样品行。', '补充样品记录。');
    }

    unknowns.forEach(function (item) {
      var key = item.key;
      var source = '原始记录第 ' + item.line + ' 行（' + key + '）。';
      if (missingIds.length || unmatched.length) {
        var details = [];
        if (missingIds.length) details.push('缺少标准测定记录 ' + missingIds.slice().sort().join('、'));
        if (unmatched.length) details.push('缺少对应配液记录 ' + unmatched.slice().sort().join('、'));
        add('测定条件', key, '信息不足', source + details.join('；') + '。', '核对并补齐同编号记录。');
        return;
      }
      var wave = number(item.row['值1']);
      var cell = (item.row['值3'] || '').trim();
      var absorbance = number(item.row['值2']);
      if (!peak || !wave || !cell || !absorbance || absorbance.coef < 0n || standards.length < 2) {
        add('测定条件', key, '信息不足', source, '补齐峰值、标准记录及未知样条件。');
        return;
      }
      var invalid = [];
      var mismatched = [];
      var absorbances = [];
      standards.forEach(function (standard) {
        var standardWave = number(standard.row['值1']);
        var standardA = number(standard.row['值2']);
        var standardCell = (standard.row['值3'] || '').trim();
        if (!standardWave || !standardA || standardA.coef < 0n || !standardCell) {
          invalid.push(String(standard.line));
          return;
        }
        if (display(standardWave) !== display(wave) || standardCell !== cell) {
          mismatched.push(String(standard.line));
        }
        absorbances.push(standardA);
      });
      if (invalid.length) {
        add('测定条件', key, '信息不足', source + ' 标准记录缺项行：' + invalid.join('、') + '。',
          '补齐标准点波长、吸光度和比色皿编号。');
      } else if (display(wave) !== display(peak) || mismatched.length) {
        add('测定条件', key, '需复核', source + ' 对照光谱峰值与标准记录，条件不同行：' +
          (mismatched.join('、') || '无') + '。', '核对波长和比色皿编号。');
      } else {
        var minA = absorbances[0];
        var maxA = absorbances[0];
        absorbances.forEach(function (a) {
          if (cmpDec(a, minA) < 0) minA = a;
          if (cmpDec(a, maxA) > 0) maxA = a;
        });
        if (display(minA) === display(maxA)) {
          add('测定条件', key, '信息不足', source, '标准点吸光度没有形成可用的覆盖范围。');
        } else if (cmpDec(absorbance, minA) < 0 || cmpDec(absorbance, maxA) > 0) {
          add('测定条件', key, '需复核', source + ' 样品吸光度 ' + display(absorbance) +
            '，标准点覆盖 ' + display(minA) + '–' + display(maxA) + '。',
            '核对适用范围及记录，交由教师复核。');
        } else {
          add('测定条件', key, '通过', source + ' 波长与比色皿记录相符，吸光度在标准点覆盖范围内。', '—');
        }
      }
    });

    return results;
  }

  function counts(results) {
    var out = { '通过': 0, '需复核': 0, '信息不足': 0 };
    results.forEach(function (row) { if (row[2] in out) out[row[2]] += 1; });
    return out;
  }

  function markdownDye(results) {
    var c = counts(results);
    var lines = ['# 染料化学实验报告自检清单', '',
      '通过 ' + c['通过'] + ' 项 / 需复核 ' + c['需复核'] + ' 项 / 信息不足 ' + c['信息不足'] + ' 项', '',
      '| 检查 | 编号 | 状态 | 证据 | 学生下一步 |', '|---|---|---|---|---|'];
    results.forEach(function (row) {
      lines.push('| ' + row.map(function (cell) {
        return String(cell).replace(/\|/g, '\\|').replace(/[\r\n]+/g, ' ');
      }).join(' | ') + ' |');
    });
    lines.push('', '结论仅覆盖模板中的配置规则。学生自行修改报告，教师负责评价。', '');
    return lines.join('\n');
  }

  /* ------------------------------------------------------------------ *
   * 通用课程规则：两个正数的比值或乘积
   * ------------------------------------------------------------------ */

  function validateRule(rule) {
    var left = rule.left, right = rule.right;
    var tolerance = number(String(rule.tolerance));
    var ids = rule.ids;
    if (([ 'ratio', 'product' ].indexOf(rule.operation) < 0) || !tolerance || tolerance.coef < 0n ||
      !Array.isArray(ids) || !ids.length || new Set(ids).size !== ids.length ||
      !rule.unit || left === right) {
      throw new Error('请核对课程规则中的运算、编号、单位和容差');
    }
    return tolerance;
  }

  function checkCourse(rule, rawText, report) {
    var tolerance = validateRule(rule);
    var raw = courseRecords(rawText, rule.left, rule.right);
    var left = rule.left, right = rule.right;
    var operator = rule.operation;
    var positiveIntegers = rule.positive_integers || [];
    var keys = new Set();
    (rule.ids || []).forEach(function (k) { keys.add(k); });
    raw.forEach(function (_, key) { keys.add(key); });
    report.forEach(function (_, key) { keys.add(key); });

    var results = [];
    Array.from(keys).sort().forEach(function (key) {
      var entry = report.get(key) || ['报告缺少此编号', '', ''];
      var location = entry[0];
      var reported = entry[1];
      var unit = entry[2];
      var record = raw.get(key);
      location = location + '；' + (record ? '原始记录第 ' + record.line + ' 行' : '原始记录缺少此编号');

      var a = number(record ? record.row[left] : '');
      var b = number(record ? record.row[right] : '');
      var missing = [];
      if (!a || !isPositive(a) || (positiveIntegers.indexOf(left) >= 0 && !isIntegral(a))) missing.push(left);
      if (!b || !isPositive(b) || (positiveIntegers.indexOf(right) >= 0 && !isIntegral(b))) missing.push(right);
      var result = number(reported);
      var status, action, evidence = location;
      if (missing.length || !result) {
        if (!result) missing.push('报告值');
        status = '信息不足';
        action = '请补充或核对' + missing.join('、');
      } else if (unit !== rule.unit) {
        status = '需复核';
        action = '请核对单位，课程规则要求 ' + rule.unit;
      } else {
        var expected = operator === 'ratio' ? divDec(a, b) : mulDec(a, b);
        if (!expected) throw new Error('请核对课程规则中的运算、编号、单位和容差');
        var sign = operator === 'ratio' ? '÷' : '×';
        evidence = location + '。' + display(a) + ' ' + sign + ' ' + display(b) + ' = ' +
          display(expected) + ' ' + rule.unit + '，报告值 ' + reported + ' ' + rule.unit;
        status = absCompare(subDec(result, expected), tolerance) <= 0 ? '通过' : '需复核';
        action = status === '通过' ? '—' : '请核对计算和报告中引用的结果';
      }
      results.push([rule.title, key, status, evidence, action]);
    });
    return results;
  }

  function markdownCourse(title, results) {
    var c = counts(results);
    var lines = ['# ' + title + '自检清单', '',
      '通过 ' + c['通过'] + ' 项 / 需复核 ' + c['需复核'] + ' 项 / 信息不足 ' + c['信息不足'] + ' 项', ''];
    results.forEach(function (row) {
      lines.push('## ' + row[1] + ' · ' + row[2], '', row[3], '', row[4], '');
    });
    return lines.join('\n');
  }

  return {
    Dec: Dec,
    number: number,
    display: display,
    parseDec: parseDec,
    parseDocx: parseDocx,
    parseCsv: parseCsv,
    dyeRecords: dyeRecords,
    courseRecords: courseRecords,
    checkDye: checkDye,
    checkCourse: checkCourse,
    markdownDye: markdownDye,
    markdownCourse: markdownCourse,
    counts: counts
  };
});
