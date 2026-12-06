(function () {
  'use strict';

  var core = window.LabCheck;
  var state = {
    mode: 'dye',
    dye: { reportBytes: null, reportName: '', rawText: null, rawName: '', caseName: '' },
    course: { reportBytes: null, reportName: '', rawText: null, rawName: '', caseName: '' },
    lastMarkdown: '',
    lastFileName: '自检清单.md'
  };

  var DEFAULT_RULE = {
    title: '单摆周期测量',
    ids: ['P1'],
    left: '总用时(s)',
    right: '全振动次数',
    positive_integers: ['全振动次数'],
    operation: 'ratio',
    unit: 's',
    tolerance: '0.005'
  };

  var SAMPLES = {
    dye_draft: { mode: 'dye', docx: '报告-初稿.docx', csv: '原始记录.csv', label: '完整记录＋初稿' },
    dye_fixed: { mode: 'dye', docx: '报告-修正版.docx', csv: '原始记录.csv', label: '完整记录＋修正版' },
    dye_missing: { mode: 'dye', docx: '报告-初稿.docx', csv: '原始记录-缺定容量.csv', label: '缺定容量＋初稿' },
    pen_draft: { mode: 'course', docx: '单摆-初稿.docx', csv: '单摆-完整.csv', label: '单摆初稿' },
    pen_fixed: { mode: 'course', docx: '单摆-修正版.docx', csv: '单摆-完整.csv', label: '单摆修正版' },
    pen_missing: { mode: 'course', docx: '单摆-初稿.docx', csv: '单摆-缺次数.csv', label: '单摆缺次数' },
    pen_fraction: { mode: 'course', docx: '单摆-修正版.docx', csv: '单摆-小数次数.csv', label: '单摆次数非整数' }
  };

  var $ = function (sel) { return document.querySelector(sel); };
  var errorBox = $('#error');
  var resultPanel = $('#result');

  /* ---------------- 文件读取 ---------------- */

  function inflateRaw(bytes) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('当前浏览器不支持本地解压，请使用较新的 Chrome 或 Edge 打开本页');
    }
    var stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Response(stream).arrayBuffer().then(function (buffer) {
      return new Uint8Array(buffer);
    });
  }

  function readReport(file) {
    return file.arrayBuffer().then(function (buffer) {
      return new Uint8Array(buffer);
    });
  }

  function setError(message) {
    if (!message) {
      errorBox.hidden = true;
      errorBox.textContent = '';
      return;
    }
    errorBox.hidden = false;
    errorBox.textContent = message;
  }

  /* ---------------- 界面状态 ---------------- */

  function bindPickers() {
    var pairs = [
      ['#dye-report', 'dye', 'report'],
      ['#dye-raw', 'dye', 'raw'],
      ['#course-report', 'course', 'report'],
      ['#course-raw', 'course', 'raw']
    ];
    pairs.forEach(function (item) {
      var input = $(item[0]);
      input.addEventListener('change', function () {
        var file = input.files && input.files[0];
        if (!file) return;
        var target = state[item[1]];
        if (item[2] === 'report') {
          readReport(file).then(function (bytes) {
            target.reportBytes = bytes;
            target.reportName = file.name;
            target.caseName = '';
            nameEl(item[1], 'report').textContent = file.name;
            setError('');
          }).catch(function () {
            setError('读取报告失败，请确认文件是 .docx');
          });
        } else {
          file.text().then(function (text) {
            target.rawText = text;
            target.rawName = file.name;
            target.caseName = '';
            nameEl(item[1], 'raw').textContent = file.name;
            setError('');
          }).catch(function () {
            setError('读取原始记录失败，请确认文件是 UTF-8 编码的 .csv');
          });
        }
      });
    });
  }

  function nameEl(mode, kind) {
    return $(mode === 'dye'
      ? (kind === 'report' ? '#dye-report-name' : '#dye-raw-name')
      : (kind === 'report' ? '#course-report-name' : '#course-raw-name'));
  }

  function switchMode(mode) {
    state.mode = mode;
    document.querySelectorAll('.tab').forEach(function (tab) {
      var active = tab.dataset.mode === mode;
      tab.classList.toggle('is-active', active);
      tab.setAttribute('aria-selected', active ? 'true' : 'false');
    });
    document.querySelectorAll('.mode').forEach(function (panel) {
      panel.hidden = panel.dataset.panel !== mode;
    });
    setError('');
  }

  /* ---------------- 载入样例 ---------------- */

  function loadSample(key, autoRun, options) {
    var sample = SAMPLES[key];
    if (!sample) return Promise.resolve();
    var target = state[sample.mode];
    return Promise.all([
      fetch('samples/' + encodeURIComponent(sample.docx)).then(function (r) {
        if (!r.ok) throw new Error('样例文件缺失');
        return r.arrayBuffer();
      }),
      fetch('samples/' + encodeURIComponent(sample.csv)).then(function (r) {
        if (!r.ok) throw new Error('样例文件缺失');
        return r.text();
      })
    ]).then(function (values) {
      target.reportBytes = new Uint8Array(values[0]);
      target.reportName = sample.docx;
      target.rawText = values[1];
      target.rawName = sample.csv;
      target.caseName = sample.label;
      nameEl(sample.mode, 'report').textContent = sample.docx;
      nameEl(sample.mode, 'raw').textContent = sample.csv;
      setError('');
      if (autoRun !== false) {
        run(sample.mode, options);
      }
    }).catch(function (error) {
      if (location.protocol === 'file:') {
        setError('通过 file:// 直接打开时浏览器会拦截样例读取，请用本地服务器或线上地址访问本页；也可以手动选择文件。');
      } else {
        setError('载入样例失败：' + error.message);
      }
    });
  }

  /* ---------------- 渲染 ---------------- */

  function statusClass(status) {
    if (status === '通过') return 'pass';
    if (status === '需复核') return 'review';
    return 'lack';
  }

  function renderDye(results, meta, scroll) {
    var counts = core.counts(results);
    renderChips(counts);
    var table = $('#result-table');
    table.innerHTML = '';
    var head = document.createElement('thead');
    head.innerHTML = '<tr><th>检查</th><th>编号</th><th>状态</th><th>证据</th><th>学生下一步</th></tr>';
    table.appendChild(head);
    var body = document.createElement('tbody');
    results.forEach(function (row) {
      var tr = document.createElement('tr');
      var cells = [row[0], row[1]];
      cells.forEach(function (text, index) {
        var td = document.createElement('td');
        td.textContent = text;
        if (index === 1) td.style.whiteSpace = 'nowrap';
        tr.appendChild(td);
      });
      var statusTd = document.createElement('td');
      statusTd.className = 'status ' + statusClass(row[2]);
      statusTd.textContent = row[2];
      tr.appendChild(statusTd);
      [row[3], row[4]].forEach(function (text) {
        var td = document.createElement('td');
        td.textContent = text;
        tr.appendChild(td);
      });
      body.appendChild(tr);
    });
    table.appendChild(body);
    showResult(meta, '结论仅覆盖模板中的配置规则。学生自行修改报告，教师负责评价。', scroll);
  }

  function renderCourse(results, meta, scroll) {
    var counts = core.counts(results);
    renderChips(counts);
    var table = $('#result-table');
    table.innerHTML = '';
    var head = document.createElement('thead');
    head.innerHTML = '<tr><th>检查</th><th>编号</th><th>状态</th><th>证据</th><th>学生下一步</th></tr>';
    table.appendChild(head);
    var body = document.createElement('tbody');
    results.forEach(function (row) {
      var tr = document.createElement('tr');
      [row[0], row[1]].forEach(function (text) {
        var td = document.createElement('td');
        td.textContent = text;
        tr.appendChild(td);
      });
      var statusTd = document.createElement('td');
      statusTd.className = 'status ' + statusClass(row[2]);
      statusTd.textContent = row[2];
      tr.appendChild(statusTd);
      [row[3], row[4]].forEach(function (text) {
        var td = document.createElement('td');
        td.textContent = text;
        tr.appendChild(td);
      });
      body.appendChild(tr);
    });
    table.appendChild(body);
    showResult(meta, '配置适用于两个正数参与的逐组计算；公式、单位与容差应由使用课程确认。', scroll);
  }

  function renderChips(counts) {
    var chips = $('#chips');
    chips.innerHTML = '';
    [['通过', 'pass'], ['需复核', 'review'], ['信息不足', 'lack']].forEach(function (item) {
      var span = document.createElement('span');
      span.className = 'chip ' + item[1];
      span.textContent = item[0] + ' ' + counts[item[0]] + ' 项';
      chips.appendChild(span);
    });
  }

  function showResult(meta, foot, scroll) {
    $('#result-meta').textContent = meta;
    $('#result-foot').textContent = foot;
    resultPanel.hidden = false;
    if (scroll && resultPanel.scrollIntoView) {
      resultPanel.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }
  }

  /* ---------------- 运行 ---------------- */

  function run(mode, options) {
    var scroll = !(options && options.scroll === false);
    var target = state[mode];
    setError('');
    if (!target.reportBytes || !target.rawText) {
      setError('请先选择报告和原始记录，或点上面的样例按钮。');
      return;
    }
    var reportPromise;
    try {
      reportPromise = core.parseDocx(target.reportBytes, inflateRaw);
    } catch (error) {
      setError('文件检查失败：' + error.message);
      return;
    }
    reportPromise.then(function (report) {
      if (mode === 'dye') {
        var results = core.checkDye(target.rawText, report);
        state.lastMarkdown = core.markdownDye(results);
        state.lastFileName = (target.caseName || '染料化学') + '_自检清单.md';
        renderDye(results, '输入：' + target.reportName + ' ＋ ' + target.rawName +
          ' · 规则：五个标准点 + 光谱选峰 + 未知样条件', scroll);
      } else {
        var rule;
        try {
          rule = JSON.parse($('#rule-json').value);
        } catch (error) {
          setError('课程规则不是有效的 JSON：' + error.message);
          return;
        }
        var courseResults = core.checkCourse(rule, target.rawText, report);
        state.lastMarkdown = core.markdownCourse(rule.title, courseResults);
        state.lastFileName = (target.caseName || rule.title) + '_自检清单.md';
        var op = rule.operation === 'product' ? '×' : '÷';
        renderCourse(courseResults, '输入：' + target.reportName + ' ＋ ' + target.rawName +
          ' · 规则：' + rule.title + '（' + rule.left + ' ' + op + ' ' + rule.right +
          '，单位 ' + rule.unit + '，容差 ±' + rule.tolerance + '）', scroll);
      }
      resultPanel.hidden = false;
    }).catch(function (error) {
      setError('文件检查失败：' + error.message);
    });
  }

  /* ---------------- 导出 ---------------- */

  function download() {
    if (!state.lastMarkdown) return;
    var blob = new Blob([state.lastMarkdown], { type: 'text/markdown;charset=utf-8' });
    var url = URL.createObjectURL(blob);
    var link = document.createElement('a');
    link.href = url;
    link.download = state.lastFileName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
  }

  function copy() {
    if (!state.lastMarkdown) return;
    var done = function () {
      var button = $('#copy');
      var text = button.textContent;
      button.textContent = '已复制';
      setTimeout(function () { button.textContent = text; }, 1500);
    };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(state.lastMarkdown).then(done, fallback);
    } else {
      fallback();
    }
    function fallback() {
      var area = document.createElement('textarea');
      area.value = state.lastMarkdown;
      document.body.appendChild(area);
      area.select();
      try { document.execCommand('copy'); done(); } catch (error) { /* 忽略 */ }
      document.body.removeChild(area);
    }
  }

  /* ---------------- 初始化 ---------------- */

  document.querySelectorAll('.tab').forEach(function (tab) {
    tab.addEventListener('click', function () { switchMode(tab.dataset.mode); });
  });

  document.querySelectorAll('.sample').forEach(function (button) {
    button.addEventListener('click', function () {
      switchMode(SAMPLES[button.dataset.case].mode);
      loadSample(button.dataset.case, true);
    });
  });

  document.querySelectorAll('.run').forEach(function (button) {
    button.addEventListener('click', function () { run(button.dataset.run); });
  });

  $('#download').addEventListener('click', download);
  $('#copy').addEventListener('click', copy);
  $('#rule-json').value = JSON.stringify(DEFAULT_RULE, null, 2);

  bindPickers();

  var params = new URLSearchParams(location.search);
  var wanted = params.get('case');
  var wantedMode = params.get('mode');
  var keepPosition = { scroll: false };
  if (wantedMode === 'course' || (wanted && SAMPLES[wanted] && SAMPLES[wanted].mode === 'course')) {
    switchMode('course');
    loadSample(wanted && SAMPLES[wanted] ? wanted : 'pen_draft', true, keepPosition);
  } else if (wanted && SAMPLES[wanted]) {
    switchMode(SAMPLES[wanted].mode);
    loadSample(wanted, true, keepPosition);
  } else {
    loadSample('dye_draft', true, keepPosition);
  }
})();
