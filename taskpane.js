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

function callGemini(userText) {
  var key = getKey();
  if (!key) return Promise.reject(new Error('Anh chưa dán Gemini API key. Mở mục Gemini API key ở trên, dán key rồi bấm Lưu key.'));
  var model = getModel();
  var contents = chatHistory.slice(-8).concat([{ role: 'user', parts: [{ text: userText }] }]);
  return fetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', 'x-goog-api-key': key },
    body: JSON.stringify({
      systemInstruction: { parts: [{ text: SYSTEM_PROMPT }] },
      contents: contents,
      generationConfig: { temperature: 0.4 }
    })
  }).then(function (res) {
    return res.json().catch(function () { return {}; }).then(function (data) {
      if (!res.ok) {
        var msg = (data.error && data.error.message) || ('HTTP ' + res.status);
        if (res.status === 404) msg = 'Model "' + model + '" không khả dụng với key này. Anh đổi model thành gemini-3.5-flash-lite hoặc gemini-3.8-flash rồi thử lại.';
        else if (res.status === 400 || res.status === 403) msg = 'Key không đúng hoặc chưa được cấp quyền. Anh kiểm tra lại API key. (' + msg + ')';
        else if (res.status === 429) msg = 'Hết lượt miễn phí tạm thời, anh chờ một lát rồi gửi lại.';
        throw new Error(msg);
      }
      var cand = data.candidates && data.candidates[0];
      var text = cand && cand.content && cand.content.parts
        ? cand.content.parts.map(function (p) { return p.text || ''; }).join('') : '';
      if (!text) throw new Error('Gemini không trả nội dung, anh thử lại.');
      return text;
    });
  });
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
