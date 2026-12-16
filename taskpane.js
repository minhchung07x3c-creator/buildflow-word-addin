'use strict';
/* Trợ lý BuildFlow — Word add-in (Office.js task pane) */
var LS_KEY = 'bfwa.geminiKey';
var LS_MODEL = 'bfwa.geminiModel';
var DEFAULT_MODEL = 'gemini-3.5-flash-lite';
var selectionText = '';
var chatHistory = [];

function $(id) { return document.getElementById(id); }
function toast(msg) {
  var t = $('toast'); t.textContent = msg; t.hidden = false;
  clearTimeout(toast._h); toast._h = setTimeout(function () { t.hidden = true; }, 3600);
}
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }

/* ---------- Số liệu Việt Nam ---------- */
function parseVnNumbers(text) {
  var out = [];
  var re = /(?<![0-9A-Za-zÀ-ỹ])-?\d{1,3}(?:\.\d{3})+(?:,\d+)?(?![A-Za-zÀ-ỹ])|(?<![0-9A-Za-zÀ-ỹ])-?\d+(?:,\d+)?(?![A-Za-zÀ-ỹ])/g;
  var m;
  while ((m = re.exec(String(text || ''))) !== null) {
    var raw = m[0];
    var val = parseFloat(raw.replace(/\./g, '').replace(',', '.'));
    if (isFinite(val)) out.push({ raw: raw, value: val });
  }
  return out;
}
function fmtVn(n) {
  var neg = n < 0; n = Math.abs(n);
  var parts = String(Math.round(n * 100) / 100).split('.');
  parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  return (neg ? '-' : '') + parts.join(',');
}
var DIGITS = ['không', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín'];
function readThree(n, full) {
  var h = Math.floor(n / 100), t = Math.floor((n % 100) / 10), u = n % 10, s = '';
  if (h > 0 || full) s += DIGITS[h] + ' trăm';
  if (t === 0) { if (u > 0 && (h > 0 || full)) s += ' lẻ ' + DIGITS[u]; else if (u > 0) s += DIGITS[u]; }
  else if (t === 1) { s += (s ? ' ' : '') + 'mười'; if (u === 5) s += ' lăm'; else if (u > 0) s += ' ' + DIGITS[u]; }
  else { s += (s ? ' ' : '') + DIGITS[t] + ' mươi'; if (u === 1) s += ' mốt'; else if (u === 5) s += ' lăm'; else if (u > 0) s += ' ' + DIGITS[u]; }
  return s.trim();
}
function numberToVietnamese(n) {
  n = Math.round(Math.abs(n));
  if (n === 0) return 'không';
  var units = ['', ' nghìn', ' triệu', ' tỷ', ' nghìn tỷ'];
  var groups = [];
  while (n > 0) { groups.push(n % 1000); n = Math.floor(n / 1000); }
  var parts = [];
  for (var i = groups.length - 1; i >= 0; i--) {
    if (groups[i] === 0) continue;
    parts.push(readThree(groups[i], i < groups.length - 1) + units[i]);
  }
  return parts.join(' ').replace(/\s+/g, ' ').trim();
}

/* ---------- Gemini ---------- */
function getKey() { return localStorage.getItem(LS_KEY) || ''; }
function getModel() {
  var m = ($('model').value || '').trim() || localStorage.getItem(LS_MODEL) || DEFAULT_MODEL;
  if (/^gemini-2\.5-/.test(m)) m = DEFAULT_MODEL;
  return m;
}
var SYSTEM_PROMPT = [
  'Bạn là trợ lý soạn thảo văn bản xây dựng cầu đường trong Microsoft Word, hỗ trợ kỹ sư trưởng.',
  'Trả lời bằng tiếng Việt, ngắn gọn, đúng nghề: công văn, báo cáo tiến độ, tờ trình, biên bản nghiệm thu/họp, đề nghị thanh toán, kế hoạch thi công.',
  'Thể thức văn bản hành chính theo Nghị định 30/2020/NĐ-CP khi soạn văn bản chính thức.',
  'TUYỆT ĐỐI không bịa số liệu, khối lượng, ngày tháng, căn cứ pháp lý. Thiếu thông tin ghi [CẦN BỔ SUNG: nội dung thiếu].',
  'Khi người dùng muốn sửa/thay đoạn đang chọn hoặc chèn đoạn mới, giải thích ngắn rồi kèm đúng MỘT khối hành động ở cuối:',
  '```bf-action',
  '{"type":"replace_selection","text":"nội dung mới thay đoạn đang chọn"}',
  '```',
  'Type hợp lệ: replace_selection, insert_at_cursor. Không tự xóa, không gửi thư, không lưu file thay người dùng.'
].join('\n');

function sleepMs(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
function isOverloadError(status, msg) {
  return status === 429 || status === 500 || status === 502 || status === 503 || status === 504 ||
    /high demand|overload|unavailable|try again later|resource_exhausted|rate limit|quá tải|đang đông/i.test(String(msg || ''));
}
function callGeminiOnce(parts, opts, model) {
  var key = getKey();
  var contents = opts.noHistory
    ? [{ role: 'user', parts: parts }]
    : chatHistory.slice(-8).concat([{ role: 'user', parts: parts }]);
  var genCfg = { temperature: opts.temperature == null ? 0.4 : opts.temperature };
  if (opts.json) genCfg.responseMimeType = 'application/json';
  return fetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', 'x-goog-api-key': key },
    body: JSON.stringify({
      systemInstruction: { parts: [{ text: opts.system || SYSTEM_PROMPT }] },
      contents: contents,
      generationConfig: genCfg
    })
  }).then(function (res) {
    return res.json().catch(function () { return {}; }).then(function (data) {
      if (!res.ok) {
        var rawMsg = (data.error && data.error.message) || ('HTTP ' + res.status);
        var msg = rawMsg;
        if (res.status === 404) msg = 'Model "' + model + '" không khả dụng với key này.';
        else if (res.status === 400 || res.status === 403) msg = 'Key không đúng hoặc chưa được cấp quyền. Anh kiểm tra lại API key. (' + rawMsg + ')';
        else if (res.status === 413) msg = 'File PDF quá lớn để gửi đọc. Anh nén hoặc tách lấy mấy trang đầu rồi nạp lại, hoặc nhập tay.';
        var err = new Error(msg);
        err.status = res.status;
        err.overload = isOverloadError(res.status, rawMsg);
        err.model = model;
        throw err;
      }
      var cand = data.candidates && data.candidates[0];
      var text = cand && cand.content && cand.content.parts
        ? cand.content.parts.map(function (x) { return x.text || ''; }).join('') : '';
      if (!text) {
        var emptyErr = new Error('Gemini không trả nội dung.');
        emptyErr.overload = true; emptyErr.model = model;
        throw emptyErr;
      }
      return text;
    });
  }, function (netErr) {
    var err = new Error('Mạng chập chờn khi gọi AI: ' + (netErr && netErr.message ? netErr.message : netErr));
    err.overload = true; err.model = model;
    throw err;
  });
}
function callGeminiParts(parts, opts) {
  opts = opts || {};
  if (!getKey()) return Promise.reject(new Error('Anh chưa dán Gemini API key. Mở mục Gemini API key ở trên, dán key rồi bấm Lưu key.'));
  var primary = getModel();
  var models = [primary, 'gemini-3.8-flash', 'gemini-3.6-flash'].filter(function (m, i, a) { return a.indexOf(m) === i; });
  var onStatus = typeof opts.onStatus === 'function' ? opts.onStatus : function (msg) { toast(msg); };
  var stage = 0;
  function attemptInStage(model, attempt, maxAttempts) {
    return callGeminiOnce(parts, opts, model).catch(function (err) {
      var canRetry = err && (err.overload || err.status === 404);
      if (!canRetry) throw err;
      if (attempt < maxAttempts) {
        var waitSec = attempt * 2 + 1; /* 3s, 5s */
        onStatus('Máy AI đang đông, em thử lại sau ' + waitSec + ' giây (lần ' + (attempt + 1) + '/' + maxAttempts + ', model ' + model + ')...');
        return sleepMs(waitSec * 1000).then(function () { return attemptInStage(model, attempt + 1, maxAttempts); });
      }
      throw err;
    });
  }
  function runStage() {
    var model = models[stage];
    var maxAttempts = stage === 0 ? 3 : 2;
    if (stage > 0) onStatus('Máy AI vẫn đang đông, em chuyển sang model dự phòng ' + model + '...');
    return attemptInStage(model, 1, maxAttempts).catch(function (err) {
      var canFallback = err && (err.overload || err.status === 404);
      if (canFallback && stage < models.length - 1) { stage++; return sleepMs(1500).then(runStage); }
      if (err && err.overload) {
        throw new Error('Máy AI đang quá tải, em đã thử lại và chuyển model dự phòng mà chưa được. Anh chờ một lát rồi bấm Thử đọc lại, hoặc nhập tay giúp em.');
      }
      throw err;
    });
  }
  return runStage();
}
function callGemini(userText, opts) {
  return callGeminiParts([{ text: userText }], opts || {});
}
function parseAction(text) {
  var m = String(text || '').match(/```bf-action\s*([\s\S]*?)```/);
  if (!m) return { clean: String(text || '').trim(), action: null };
  var clean = String(text).replace(m[0], '').trim();
  try {
    var a = JSON.parse(m[1].trim());
    if ((a.type === 'replace_selection' || a.type === 'insert_at_cursor') && a.text && String(a.text).trim()) {
      return { clean: clean, action: { type: a.type, text: String(a.text) } };
    }
  } catch (e) { /* khối hỏng: bỏ qua, chỉ hiện chữ */ }
  return { clean: clean, action: null };
}

/* ---------- Word: vùng chọn ---------- */
function refreshSelection() {
  if (typeof Word === 'undefined') return Promise.resolve('');
  return Word.run(function (ctx) {
    var sel = ctx.document.getSelection();
    sel.load('text');
    return ctx.sync().then(function () {
      selectionText = sel.text || '';
      var box = $('selectionBox');
      if (selectionText.trim()) {
        box.textContent = selectionText;
        box.classList.remove('empty');
      } else {
        box.textContent = 'Anh bôi đen một đoạn trong Word, đoạn đó tự hiện ở đây.';
        box.classList.add('empty');
      }
      return selectionText;
    });
  }).catch(function () { return selectionText; });
}
function requireSelection() {
  return refreshSelection().then(function (t) {
    if (!t.trim()) { toast('Anh chưa bôi đen đoạn nào trong Word.'); return null; }
    return t;
  });
}

/* ---------- Word: định dạng nhanh ---------- */
function applyFormat(kind) {
  return requireSelection().then(function (t) {
    if (!t) return;
    return Word.run(function (ctx) {
      var sel = ctx.document.getSelection();
      if (kind === 'italic') sel.font.italic = true;
      else if (kind === 'bold') sel.font.bold = true;
      else if (kind === 'underline') sel.font.underline = 'Single';
      else if (kind === 'size13') sel.font.size = 13;
      else if (kind === 'size14') sel.font.size = 14;
      else if (kind === 'center') {
        var paras = sel.paragraphs; paras.load('items');
        return ctx.sync().then(function () {
          paras.items.forEach(function (p) { p.alignment = 'Centered'; });
          return ctx.sync();
        }).then(function () { toast('Đã căn giữa. Ctrl+Z để hoàn tác.'); });
      } else if (kind === 'clear') {
        sel.font.bold = false; sel.font.italic = false;
        sel.font.underline = 'None'; sel.font.color = 'Automatic';
      }
      return ctx.sync();
    }).then(function () { toast('Đã áp định dạng. Ctrl+Z trong Word để hoàn tác.'); })
      .catch(function (e) { toast('Chưa định dạng được: ' + e.message); });
  });
}

/* ---------- Word: áp dụng thẻ hành động ---------- */
function applyAction(action) {
  return Word.run(function (ctx) {
    var sel = ctx.document.getSelection();
    if (action.type === 'replace_selection') sel.insertText(action.text, 'Replace');
    else sel.insertText(action.text, 'After');
    return ctx.sync();
  }).then(function () {
    toast('Đã áp dụng vào Word. Ctrl+Z để hoàn tác.');
    refreshSelection();
  }).catch(function (e) { toast('Chưa áp dụng được: ' + e.message); });
}

/* ---------- Chat UI ---------- */
function addMsg(cls, text) {
  var d = document.createElement('div');
  d.className = 'msg ' + cls; d.textContent = text;
  $('chatLog').appendChild(d);
  $('chatLog').scrollTop = $('chatLog').scrollHeight;
  return d;
}
function addActionCard(action) {
  var d = document.createElement('div');
  d.className = 'msg action';
  d.innerHTML = '<b>' + (action.type === 'replace_selection' ? 'Thay đoạn đang chọn bằng:' : 'Chèn tại con trỏ:') + '</b>' +
    '<div class="new">' + esc(action.text) + '</div>' +
    '<div class="row"><button class="primary" data-act="apply">Áp dụng</button><button data-act="dismiss">Bỏ qua</button></div>';
  d.querySelector('[data-act="apply"]').addEventListener('click', function () {
    applyAction(action).then(function () { d.remove(); });
  });
  d.querySelector('[data-act="dismiss"]').addEventListener('click', function () { d.remove(); });
  $('chatLog').appendChild(d);
  $('chatLog').scrollTop = $('chatLog').scrollHeight;
}
function sendToGemini(prompt, displayText) {
  addMsg('user', displayText || prompt);
  var waiting = addMsg('ai', 'Đang nghĩ...');
  $('sendChat').disabled = true;
  return callGemini(prompt).then(function (text) {
    waiting.remove();
    var parsed = parseAction(text);
    if (parsed.clean) addMsg('ai', parsed.clean);
    if (parsed.action) addActionCard(parsed.action);
    chatHistory.push({ role: 'user', parts: [{ text: prompt }] });
    chatHistory.push({ role: 'model', parts: [{ text: text }] });
  }).catch(function (e) {
    waiting.remove(); addMsg('err', e.message);
  }).then(function () { $('sendChat').disabled = false; });
}

/* ---------- Số liệu ---------- */
function showNum(html) { var r = $('numResult'); r.innerHTML = html; r.hidden = false; }
function numAction(kind) {
  requireSelection().then(function (t) {
    if (!t) return;
    var nums = parseVnNumbers(t);
    if (!nums.length) { showNum('Vùng chọn chưa có số nào để tính.'); return; }
    if (kind === 'sum') {
      var total = nums.reduce(function (a, n) { return a + n.value; }, 0);
      showNum('Các số: ' + nums.map(function (n) { return esc(n.raw); }).join(' + ') +
        '\n<b>Tổng = ' + fmtVn(total) + '</b> (' + numberToVietnamese(total) + ')');
    } else if (kind === 'check') {
      if (nums.length < 3) { showNum('Cần ít nhất 3 số để kiểm tra: các số hạng và tổng ở cuối.'); return; }
      var total2 = nums[nums.length - 1].value;
      var sum = nums.slice(0, -1).reduce(function (a, n) { return a + n.value; }, 0);
      var ok = Math.abs(sum - total2) < 0.005;
      showNum('Cộng các số trước số cuối: ' + fmtVn(sum) + '\nSố cuối ghi: ' + fmtVn(total2) +
        '\n<b>' + (ok ? '✓ Khớp.' : '✗ Lệch ' + fmtVn(Math.abs(sum - total2)) + '.') + '</b>');
    } else if (kind === 'words') {
      showNum(nums.map(function (n) {
        return esc(n.raw) + ' → <b>' + numberToVietnamese(n.value) + '</b>';
      }).join('\n'));
    }
  });
}

/* ---------- Khởi tạo ---------- */
function init() {
  var savedModel = localStorage.getItem(LS_MODEL);
  if (savedModel && !/^gemini-2\.5-/.test(savedModel)) $('model').value = savedModel;
  if (getKey()) {
    $('keyStatus').textContent = '✓ Đã có Gemini API key (model ' + getModel() + ').';
  } else {
    $('keyDetails').open = true;
  }
  $('saveKey').addEventListener('click', function () {
    var k = $('apiKey').value.trim();
    if (k) localStorage.setItem(LS_KEY, k);
    localStorage.setItem(LS_MODEL, getModel());
    $('apiKey').value = '';
    $('keyStatus').textContent = getKey() ? '✓ Đã lưu key (model ' + getModel() + ').' : 'Chưa có key.';
    toast('Đã lưu key trên máy này.');
  });
  $('clearKey').addEventListener('click', function () {
    localStorage.removeItem(LS_KEY);
    $('keyStatus').textContent = 'Đã xóa key.';
  });
  $('testKey').addEventListener('click', function () {
    $('keyStatus').textContent = 'Đang kiểm tra...';
    callGemini('Trả lời đúng một chữ: OK').then(function () {
      $('keyStatus').textContent = '✓ Key dùng được, model ' + getModel() + '.';
    }).catch(function (e) { $('keyStatus').textContent = '✗ ' + e.message; });
  });
  document.querySelectorAll('[data-fmt]').forEach(function (b) {
    b.addEventListener('click', function () { applyFormat(b.getAttribute('data-fmt')); });
  });
  document.querySelectorAll('[data-rewrite]').forEach(function (b) {
    b.addEventListener('click', function () {
      requireSelection().then(function (t) {
        if (!t) return;
        sendToGemini('Hãy viết lại đoạn đang chọn sau đây theo yêu cầu: ' + b.getAttribute('data-rewrite') +
          '. Bắt buộc kèm khối bf-action replace_selection chứa toàn bộ đoạn mới.\n\nĐoạn đang chọn:\n' + t,
          b.textContent);
      });
    });
  });
  $('numSum').addEventListener('click', function () { numAction('sum'); });
  $('numCheck').addEventListener('click', function () { numAction('check'); });
  $('numWords').addEventListener('click', function () { numAction('words'); });
  function doSend(insertMode) {
    var q = $('chatInput').value.trim();
    if (!q) { toast('Anh nhập câu hỏi trước nhé.'); return; }
    $('chatInput').value = '';
    refreshSelection().then(function (t) {
      var prompt = q;
      if (insertMode) prompt += '\nSoạn thành đoạn văn hoàn chỉnh và bắt buộc kèm khối bf-action insert_at_cursor chứa đoạn đó.';
      else if (t.trim()) prompt += '\n\nĐoạn đang bôi đen trong Word:\n' + t + '\nNếu cần sửa đoạn này, bắt buộc kèm khối bf-action replace_selection.';
      sendToGemini(prompt, q);
    });
  }
  $('sendChat').addEventListener('click', function () { doSend(false); });
  $('draftInsert').addEventListener('click', function () { doSend(true); });
  $('chatInput').addEventListener('keydown', function (e) {
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); doSend(false); }
  });
  refreshSelection();
  if (typeof Office !== 'undefined' && Office.context && Office.context.document) {
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, function () { refreshSelection(); });
  }
  setInterval(refreshSelection, 1500);
}
if (typeof Office !== 'undefined' && Office.onReady) {
  Office.onReady(function () { init(); });
} else if (typeof document !== 'undefined') {
  document.addEventListener('DOMContentLoaded', init);
}
/* Cho harness kiểm tra ngoài Word */
if (typeof module !== 'undefined' && module.exports) {
  module.exports = { parseVnNumbers: parseVnNumbers, fmtVn: fmtVn, numberToVietnamese: numberToVietnamese, parseAction: parseAction };
}

/* ---------- Soạn văn bản giống video: PDF gốc + Excel phụ lục ---------- */
var draftMode = 'Vừa';
var excelSheets = {}; /* tên sheet -> mảng hàng */
function extractMeta(text) {
  var t = String(text || '').replace(/\s+/g, ' ');
  var so = (t.match(/Số\s*[:.]?\s*([0-9]{1,6}\s*\/\s*[A-ZÀ-Ỹ0-9.\-]{2,30})/i) || [])[1] || '';
  var ngay = '';
  var mNgay = t.match(/ngày\s+(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})/i);
  if (mNgay) ngay = mNgay[1] + '/' + mNgay[2] + '/' + mNgay[3];
  else { var m2 = t.match(/\b(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})\b/); if (m2) ngay = m2[1] + '/' + m2[2] + '/' + m2[3]; }
  var trich = (t.match(/V\/v\s*[:.]?\s*([^.;]{8,220})/i) || [])[1] || '';
  if (!trich) trich = (t.match(/Về việc\s+([^.;]{8,220})/i) || [])[1] || '';
  var lines = String(text || '').split(/\n+/).map(function (s) { return s.trim(); }).filter(Boolean);
  var coQuan = '';
  for (var i = 0; i < Math.min(lines.length, 8); i++) {
    if (/^(SỞ|ỦY BAN|UBND|BỘ|BAN|CÔNG TY|TỔNG CÔNG TY|CỤC|CHI CỤC)/i.test(lines[i]) && lines[i].length < 90) { coQuan = lines[i]; break; }
  }
  return { so: so.replace(/\s+/g, ''), ngay: ngay, trichYeu: trich.trim(), coQuan: coQuan };
}

var OCR_MAX_PDF_BYTES = 15 * 1024 * 1024; /* inlineData: giữ request dưới giới hạn Gemini */
function arrayBufferToBase64(buf) {
  var bytes = new Uint8Array(buf), bin = '', CHUNK = 0x8000;
  for (var i = 0; i < bytes.length; i += CHUNK) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + CHUNK));
  }
  return btoa(bin);
}
function parseOcrJson(text) {
  var t = String(text || '').trim().replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '');
  var a = t.indexOf('{'), b = t.lastIndexOf('}');
  if (a >= 0 && b > a) t = t.slice(a, b + 1);
  var o = JSON.parse(t);
  return {
    so: String(o.soVanBan || o.so || '').trim(),
    ngay: String(o.ngay || '').trim(),
    trichYeu: String(o.trichYeu || '').trim(),
    coQuan: String(o.coQuanBanHanh || o.coQuan || '').trim(),
    noiDungChinh: String(o.noiDungChinh || '').trim(),
    noiDungGoc: String(o.noiDungGoc || '').trim()
  };
}
function ocrPromptText() {
  return [
    'Đây là bản quét ảnh một văn bản hành chính/xây dựng Việt Nam. Hãy đọc chữ trong file (OCR) thật cẩn thận, giữ đúng số liệu, số ký hiệu, ngày tháng.',
    'Chỉ trả về đúng một JSON, không giải thích, theo mẫu:',
    '{"soVanBan":"số ký hiệu, vd 1245/SGTVT-KT, không rõ để rỗng","ngay":"ngày ban hành dạng dd/mm/yyyy, không rõ để rỗng","trichYeu":"trích yếu/về việc","coQuanBanHanh":"cơ quan ban hành ở đầu văn bản","noiDungChinh":"tóm tắt nội dung chính, các số liệu quan trọng","noiDungGoc":"toàn văn chữ đọc được trong văn bản, giữ xuống dòng theo đoạn"}',
    'Chỗ nào mờ không đọc chắc thì để rỗng hoặc ghi [không rõ], tuyệt đối không bịa.'
  ].join('\n');
}
function renderPdfPagesAsImages(pdf, maxPages) {
  /* PDF quá lớn: chụp mấy trang đầu thành ảnh JPEG gửi OCR thay cả file */
  var parts = [], chain = Promise.resolve();
  var n = Math.min(pdf.numPages, maxPages || 4);
  for (var p = 1; p <= n; p++) {
    (function (pageNo) {
      chain = chain.then(function () {
        return pdf.getPage(pageNo).then(function (page) {
          var viewport = page.getViewport({ scale: 1.6 });
          var canvas = document.createElement('canvas');
          canvas.width = Math.floor(viewport.width); canvas.height = Math.floor(viewport.height);
          return page.render({ canvasContext: canvas.getContext('2d'), viewport: viewport }).promise.then(function () {
            var dataUrl = canvas.toDataURL('image/jpeg', 0.82);
            parts.push({ inlineData: { mimeType: 'image/jpeg', data: dataUrl.split(',')[1] } });
          });
        });
      });
    })(p);
  }
  return chain.then(function () { return parts; });
}
var lastOcrJob = null;
function ocrScannedPdf(file, buf, pdf) {
  lastOcrJob = { file: file, buf: buf, pdf: pdf };
  if (!getKey()) {
    $('pdfStatus').textContent = 'PDF này là bản quét ảnh. Anh dán Gemini API key ở mục trên rồi nạp lại để em đọc bằng AI, hoặc nhập tay số/ngày/trích yếu ở dưới.';
    return Promise.resolve();
  }
  $('pdfStatus').textContent = 'Đang đọc PDF quét bằng AI, anh chờ chút nhé...';
  var partsPromise;
  if (buf.byteLength <= OCR_MAX_PDF_BYTES) {
    partsPromise = Promise.resolve([
      { text: ocrPromptText() },
      { inlineData: { mimeType: 'application/pdf', data: arrayBufferToBase64(buf) } }
    ]);
  } else {
    $('pdfStatus').textContent = 'PDF khá lớn, em chụp mấy trang đầu gửi AI đọc, anh chờ chút nhé...';
    partsPromise = renderPdfPagesAsImages(pdf, 4).then(function (imgs) {
      return [{ text: ocrPromptText() }].concat(imgs);
    });
  }
  return partsPromise.then(function (parts) {
    return callGeminiParts(parts, {
      noHistory: true, json: true, temperature: 0.1,
      onStatus: function (msg) { $('pdfStatus').textContent = msg; },
      system: 'Bạn là công cụ OCR văn bản hành chính Việt Nam. Chỉ trả JSON đúng mẫu được yêu cầu, không bịa nội dung.'
    });
  }).then(function (text) {
    var meta = parseOcrJson(text);
    if (meta.so) $('metaSo').value = meta.so;
    if (meta.ngay) $('metaNgay').value = meta.ngay;
    if (meta.coQuan) $('metaCoQuan').value = meta.coQuan;
    if (meta.trichYeu) $('metaTrichYeu').value = meta.trichYeu;
    var body = meta.noiDungGoc || meta.noiDungChinh;
    if (body) $('pdfText').value = body;
    if (!meta.so && !meta.trichYeu && !body) throw new Error('AI chưa đọc rõ được chữ trong bản quét này.');
    $('pdfStatus').textContent = '✓ AI đã đọc PDF quét ' + file.name + '. Anh kiểm tra số/ngày/trích yếu ở dưới, sai thì sửa trước khi soạn.';
  }).catch(function (e) {
    $('pdfStatus').innerHTML = '✗ AI chưa đọc được PDF quét: ' + esc(e.message) +
      ' <button type="button" id="ocrRetryBtn">Thử đọc lại</button> hoặc anh nhập tay số/ngày/trích yếu và dán nội dung gốc vào ô dưới giúp em.';
    var btn = $('ocrRetryBtn');
    if (btn && lastOcrJob) btn.addEventListener('click', function () { ocrScannedPdf(lastOcrJob.file, lastOcrJob.buf, lastOcrJob.pdf); });
  });
}
function readPdfFile(file) {
  $('pdfStatus').textContent = 'Đang đọc PDF...';
  var rawBuf = null, pdfDoc = null;
  return file.arrayBuffer().then(function (buf) {
    rawBuf = buf.slice(0); /* pdf.js có thể tách buffer gốc, giữ bản sao cho OCR */
    if (typeof pdfjsLib === 'undefined') throw new Error('Chưa tải được thư viện đọc PDF, anh kiểm tra mạng rồi nạp lại.');
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    return pdfjsLib.getDocument({ data: buf }).promise;
  }).then(function (pdf) {
    pdfDoc = pdf;
    var pages = [];
    var chain = Promise.resolve();
    for (var p = 1; p <= Math.min(pdf.numPages, 20); p++) {
      (function (pageNo) {
        chain = chain.then(function () {
          return pdf.getPage(pageNo).then(function (page) { return page.getTextContent(); })
            .then(function (tc) {
              var line = '', out = [];
              tc.items.forEach(function (it) { line += it.str + ' '; if (it.hasEOL) { out.push(line.trim()); line = ''; } });
              if (line.trim()) out.push(line.trim());
              pages.push(out.join('\n'));
            });
        });
      })(p);
    }
    return chain.then(function () { return pages.join('\n'); });
  }).then(function (text) {
    $('pdfText').value = text;
    if (text.replace(/\s/g, '').length < 40) {
      return ocrScannedPdf(file, rawBuf, pdfDoc);
    }
    var meta = extractMeta(text);
    if (meta.so) $('metaSo').value = meta.so;
    if (meta.ngay) $('metaNgay').value = meta.ngay;
    if (meta.coQuan) $('metaCoQuan').value = meta.coQuan;
    if (meta.trichYeu) $('metaTrichYeu').value = meta.trichYeu;
    $('pdfStatus').textContent = '✓ Đã đọc ' + file.name + '. Anh kiểm tra số/ngày/trích yếu ở dưới, sai thì sửa trước khi soạn.';
  }).catch(function (e) { $('pdfStatus').textContent = '✗ Chưa đọc được PDF: ' + e.message; });
}
function sheetToRows(ws) {
  return XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false })
    .filter(function (r) { return r.some(function (c) { return String(c).trim() !== ''; }); });
}
function renderSheetPreview() {
  var name = $('sheetSelect').value;
  var rows = excelSheets[name] || [];
  if (!rows.length) { $('sheetPreview').innerHTML = ''; return; }
  var html = '<table>' + rows.slice(0, 30).map(function (r) {
    return '<tr>' + r.slice(0, 12).map(function (c) { return '<td>' + esc(c) + '</td>'; }).join('') + '</tr>';
  }).join('') + '</table>';
  $('sheetPreview').innerHTML = html;
  $('xlsxStatus').textContent = '✓ Sheet "' + name + '": ' + rows.length + ' hàng. Bảng này sẽ chèn thành bảng Word thật ở phụ lục.';
}
function readXlsxFile(file) {
  $('xlsxStatus').textContent = 'Đang đọc Excel...';
  return file.arrayBuffer().then(function (buf) {
    if (typeof XLSX === 'undefined') throw new Error('Chưa tải được thư viện Excel, anh kiểm tra mạng rồi nạp lại.');
    var wb = XLSX.read(buf, { type: 'array' });
    excelSheets = {};
    $('sheetSelect').innerHTML = '';
    wb.SheetNames.forEach(function (name) {
      excelSheets[name] = sheetToRows(wb.Sheets[name]);
      var opt = document.createElement('option'); opt.value = name; opt.textContent = name;
      $('sheetSelect').appendChild(opt);
    });
    renderSheetPreview();
  }).catch(function (e) { $('xlsxStatus').textContent = '✗ Chưa đọc được Excel: ' + e.message; });
}
function excelAsText() {
  var rows = excelSheets[$('sheetSelect').value] || [];
  return rows.slice(0, 80).map(function (r) { return r.join(' | '); }).join('\n').slice(0, 8000);
}
function draftPrompt() {
  var modeGuide = draftMode === 'Nhanh'
    ? 'Soạn ngắn gọn, đủ ý chính, khoảng 1 trang.'
    : draftMode === 'Sâu'
      ? 'Soạn chi tiết, đầy đủ căn cứ, phân tích, kiến nghị, khoảng 2-3 trang.'
      : 'Soạn vừa đủ, rõ ràng, khoảng 1-2 trang.';
  return [
    'Hãy soạn một văn bản loại: ' + $('docType').value + '. ' + modeGuide,
    'Thể thức Nghị định 30/2020/NĐ-CP: quốc hiệu, tiêu ngữ, tên cơ quan, số ký hiệu để [CẦN BỔ SUNG: số], địa danh ngày tháng, tên loại văn bản, trích yếu, kính gửi, nội dung các mục, nơi nhận, chữ ký để trống [CẦN BỔ SUNG: họ tên người ký].',
    'Căn cứ văn bản gốc: số ' + ($('metaSo').value || '[chưa rõ]') + ', ngày ' + ($('metaNgay').value || '[chưa rõ]') +
      ', cơ quan ' + ($('metaCoQuan').value || '[chưa rõ]') + ', trích yếu: ' + ($('metaTrichYeu').value || '[chưa rõ]') + '.',
    $('draftNote').value.trim() ? 'Yêu cầu thêm của anh: ' + $('draftNote').value.trim() : '',
    'TUYỆT ĐỐI không bịa số liệu. Chỉ dùng số trong văn bản gốc và bảng Excel dưới đây. Thiếu ghi [CẦN BỔ SUNG: nội dung].',
    'Không kèm khối bf-action. Chỉ trả toàn văn văn bản đã soạn.',
    '\n--- NỘI DUNG VĂN BẢN GỐC ---\n' + $('pdfText').value.slice(0, 12000),
    excelAsText() ? '\n--- BẢNG EXCEL PHỤ LỤC (sheet ' + $('sheetSelect').value + ') ---\n' + excelAsText() : ''
  ].filter(Boolean).join('\n');
}
function doDraft() {
  if (!$('pdfText').value.trim() && !$('metaTrichYeu').value.trim()) {
    toast('Anh nạp PDF gốc hoặc nhập trích yếu trước nhé.'); return;
  }
  $('doDraft').disabled = true;
  $('draftStatus').textContent = 'Đang soạn ' + $('docType').value + ' mức ' + draftMode + '...';
  callGemini(draftPrompt(), { onStatus: function (msg) { $('draftStatus').textContent = msg; } }).then(function (text) {
    $('draftResult').value = parseAction(text).clean || text;
    $('resultCard').hidden = false;
    $('draftStatus').textContent = '✓ Soạn xong. Anh sửa trực tiếp trong ô kết quả rồi bấm Chèn vào Word.';
    $('resultCard').scrollIntoView({ behavior: 'smooth' });
  }).catch(function (e) { $('draftStatus').textContent = '✗ ' + e.message; })
    .then(function () { $('doDraft').disabled = false; });
}
function insertDraft(replaceAll) {
  var text = $('draftResult').value.trim();
  if (!text) { toast('Chưa có kết quả để chèn.'); return; }
  var rows = excelSheets[$('sheetSelect').value] || [];
  Word.run(function (ctx) {
    var range;
    if (replaceAll) { ctx.document.body.clear(); range = ctx.document.body.getRange('Start'); }
    else range = ctx.document.getSelection();
    range.insertText(text, replaceAll ? 'Start' : 'After');
    if (rows.length) {
      var cols = Math.max.apply(null, rows.map(function (r) { return r.length; }));
      var values = rows.slice(0, 100).map(function (r) {
        var row = r.slice(0, cols).map(function (c) { return String(c); });
        while (row.length < cols) row.push('');
        return row;
      });
      var end = ctx.document.body.getRange('End');
      end.insertText('\nPHỤ LỤC\n', 'Before');
      ctx.document.body.getRange('End').insertTable(values.length, cols, 'Before', values);
    }
    return ctx.sync().then(function () {
      var marks = text.match(/\[CẦN BỔ SUNG[^\]]*\]/g) || [];
      var searches = marks.slice(0, 30).map(function (mk) {
        var found = ctx.document.body.search(mk, { matchCase: false });
        found.load('items'); return found;
      });
      return ctx.sync().then(function () {
        searches.forEach(function (f) { f.items.forEach(function (r) { r.font.highlightColor = 'Yellow'; }); });
        return ctx.sync();
      });
    });
  }).then(function () { toast('Đã chèn vào Word, chỗ cần bổ sung tô vàng. Ctrl+Z để hoàn tác.'); })
    .catch(function (e) { toast('Chưa chèn được: ' + e.message); });
}
function initDraft() {
  function showTab(draft) {
    $('paneDraft').hidden = !draft; $('paneChat').hidden = draft;
    $('tabDraft').classList.toggle('active', draft);
    $('tabChat').classList.toggle('active', !draft);
  }
  $('tabDraft').addEventListener('click', function () { showTab(true); });
  $('tabChat').addEventListener('click', function () { showTab(false); refreshSelection(); });
  $('pdfFile').addEventListener('change', function () { if (this.files[0]) readPdfFile(this.files[0]); });
  $('xlsxFile').addEventListener('change', function () { if (this.files[0]) readXlsxFile(this.files[0]); });
  $('sheetSelect').addEventListener('change', renderSheetPreview);
  document.querySelectorAll('#modeChips [data-mode]').forEach(function (b) {
    b.addEventListener('click', function () {
      draftMode = b.getAttribute('data-mode');
      document.querySelectorAll('#modeChips [data-mode]').forEach(function (x) { x.classList.toggle('modeOn', x === b); });
    });
  });
  $('doDraft').addEventListener('click', doDraft);
  $('insertCursor').addEventListener('click', function () { insertDraft(false); });
  $('insertReplace').addEventListener('click', function () { insertDraft(true); });
  $('copyDraft').addEventListener('click', function () {
    var ta = $('draftResult'); ta.select();
    if (navigator.clipboard) navigator.clipboard.writeText(ta.value).then(function () { toast('Đã sao chép kết quả.'); });
    else { document.execCommand('copy'); toast('Đã sao chép kết quả.'); }
  });
}
var _initOld = init;
init = function () { _initOld(); initDraft(); };
if (typeof module !== 'undefined' && module.exports) {
  module.exports.extractMeta = extractMeta;
  module.exports.parseOcrJson = parseOcrJson;
}
