/*
 * Biên bản coi kiểm tra – phần giao diện
 * ---------------------------------------
 * Điều khiển 5 bước trên trang: tải file → chọn buổi → nhập môn → phân công → xuất Word.
 * Mọi việc đọc file, phân công, dựng biên bản nằm ở core.js (đối tượng BB).
 */
(function () {
  'use strict';

  const $ = id => document.getElementById(id);
  const esc = s =>
    String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
  const clampInt = (v, min, max, def) => {
    const n = parseInt(v, 10);
    return Number.isFinite(n) ? Math.min(max, Math.max(min, n)) : def;
  };
  const MAX_FILE_MB = 20;
  const ICON_WARN = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 9v4m0 4h.01M10.3 3.9 2.4 18a2 2 0 0 0 1.7 3h15.8a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0Z"/></svg>';
  const ICON_OK = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M20 6 9 17l-5-5"/></svg>';

  /* ---------- Lưu cài đặt trên trình duyệt (giữ khóa cũ "bbct_" để không mất dữ liệu đã nhớ) ---------- */
  const storeHooks = [];
  const store = {
    get(k, d) {
      try {
        const v = localStorage.getItem('bbct_' + k);
        return v == null ? d : JSON.parse(v);
      } catch (e) {
        return d;
      }
    },
    set(k, v) {
      try {
        localStorage.setItem('bbct_' + k, JSON.stringify(v));
        storeHooks.forEach(f => f(k));
        return true;
      } catch (e) {
        return false;
      }
    },
    del(k) {
      try {
        localStorage.removeItem('bbct_' + k);
        storeHooks.forEach(f => f(k));
      } catch (e) {}
    },
    clear() {
      try {
        Object.keys(localStorage)
          .filter(k => k.startsWith('bbct_'))
          .forEach(k => localStorage.removeItem(k));
      } catch (e) {}
    },
  };

  /* ---------- Trạng thái ---------- */
  const state = {
    data: null, // kết quả đọc file PCCT
    ses: null, // buổi đang chọn
    thay: {}, // người gác thay trong buổi: { tên người được phân công: { name, to } }
    list: null, // danh sách phân công của buổi
    commonOverrides: {}, // sửa nhiệm vụ môn chung ở buổi thi theo ca
    caPlan: {}, // kết quả bốc thăm theo ca và phòng
    subjects: [], // [{ name, time }]
    hshn: null, // danh sách học sinh hòa nhập
    pins: {}, // người thầy cô tự chọn: { tên: 'HL' | 'VP' }
    seatFile: null, // sơ đồ chỗ ngồi từ file tải lên { name, rows, cols }
    tk: '', // thư ký buổi thi = người ghi biên bản (trống = để chỗ ghi tay)
    hd: '', // thư ký hội đồng thi do BGH phân công (trống = người điều hành)
    siso: {}, // sĩ số: { phòng: 'số' }
    vang: {}, // học sinh vắng: { môn: { phòng: [SBD, …] } }
  };

  /* ---------- Tiện ích hiển thị ---------- */
  function alertHtml(kind, title, body) {
    const icon = kind === 'ok' ? ICON_OK : ICON_WARN;
    return `<div class="alert alert-${kind}" role="${kind === 'err' ? 'alert' : 'status'}">${icon}<div><b>${esc(title)}</b>${body || ''}</div></div>`;
  }
  function errorHtml(err, fallback) {
    const isUser = err && err.name === 'UserError';
    const title = isUser ? err.message : fallback;
    const hint = isUser ? err.hint : 'Thầy cô thử lại, hoặc mở file bằng Excel rồi lưu thành .xlsx và tải lên lại.';
    if (!isUser && err) console.error(err);
    return alertHtml('err', title, hint ? `<p>${esc(hint)}</p>` : '');
  }
  function toast(msg, kind) {
    const el = document.createElement('div');
    el.className = 'toast' + (kind === 'err' ? ' err' : '');
    el.textContent = msg;
    $('toasts').appendChild(el);
    setTimeout(() => el.remove(), 4500);
  }
  function setBusy(btn, busy, label) {
    if (busy) {
      btn.dataset.label = btn.innerHTML;
      btn.classList.add('busy');
      btn.disabled = true;
      btn.textContent = label || 'Đang tạo…';
    } else {
      btn.classList.remove('busy');
      btn.disabled = false;
      if (btn.dataset.label) btn.innerHTML = btn.dataset.label;
    }
  }
  const readFile = f => f.arrayBuffer().then(b => new Uint8Array(b));
  function checkExcelFile(f) {
    if (!/\.(xlsx|xlsm|xls)$/i.test(f.name))
      throw new BB.UserError(
        `"${f.name}" không phải file Excel.`,
        /\.(docx?|pdf)$/i.test(f.name)
          ? 'Trang cần file Excel (.xlsx). Nếu trường gửi file Word hoặc PDF, thầy cô xin file Excel gốc.'
          : 'Thầy cô chọn file có đuôi .xlsx hoặc .xls.',
      );
    if (f.size > MAX_FILE_MB * 1024 * 1024)
      throw new BB.UserError(`File quá lớn (${(f.size / 1048576).toFixed(1)} MB).`, `File phân công thường dưới ${MAX_FILE_MB} MB. Thầy cô kiểm tra lại có chọn đúng file không.`);
    if (f.size === 0) throw new BB.UserError('File trống, không có dữ liệu.', 'Thầy cô kiểm tra lại file.');
  }

  /* ---------- Các bước ---------- */
  let availableStep = 1;
  const stepper = $('stepper');
  function step(available, current = available) {
    availableStep = available;
    stepper.querySelectorAll('button').forEach((button, index) => {
      const n = index + 1;
      button.disabled = n > available;
      button.parentElement.classList.toggle('done', n < available);
      if (n === current) button.setAttribute('aria-current', 'step');
      else button.removeAttribute('aria-current');
    });
    for (let i = 2; i <= 5; i++) $('s' + i).classList.toggle('locked', i > available);
  }
  const scrollTo = id => requestAnimationFrame(() => $(id).scrollIntoView({ block: 'start' }));
  function goToStep(n) {
    step(availableStep, n);
    const title = $('s' + n + 't');
    title.tabIndex = -1;
    title.focus({ preventScroll: true });
    scrollTo('s' + n);
  }
  stepper.addEventListener('click', e => {
    const button = e.target.closest('button[data-step]');
    if (button && !button.disabled) goToStep(+button.dataset.step);
  });
  $('reviewBtn').addEventListener('click', () => goToStep(5));

  /* ---------- Thư viện ---------- */
  function libsReady() {
    const miss = [];
    if (typeof XLSX === 'undefined') miss.push('đọc Excel');
    if (typeof docx === 'undefined') miss.push('tạo Word');
    if (typeof JSZip === 'undefined') miss.push('nén .zip');
    if (typeof BB === 'undefined') miss.push('lõi biên bản');
    return miss;
  }

  /* =========================================================
     Bước 1 – file phân công
     ========================================================= */
  const drop = $('drop');
  drop.addEventListener('click', () => $('file').click());
  drop.addEventListener('keydown', e => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      $('file').click();
    }
  });
  ['dragenter', 'dragover'].forEach(ev =>
    drop.addEventListener(ev, e => {
      e.preventDefault();
      drop.classList.add('over');
    }),
  );
  ['dragleave', 'dragend'].forEach(ev => drop.addEventListener(ev, () => drop.classList.remove('over')));
  drop.addEventListener('drop', e => {
    e.preventDefault();
    drop.classList.remove('over');
    const f = e.dataTransfer && e.dataTransfer.files[0];
    if (f) loadPcct(f);
  });
  // Chặn trình duyệt mở file khi thả nhầm ra ngoài ô.
  window.addEventListener('dragover', e => e.preventDefault());
  window.addEventListener('drop', e => e.preventDefault());

  $('file').addEventListener('change', e => {
    const f = e.target.files[0];
    e.target.value = ''; // để chọn lại cùng một file (sau khi sửa) vẫn nhận
    if (f) loadPcct(f);
  });
  $('fileAgain').addEventListener('click', () => $('file').click());
  $('fileBuiltin').addEventListener('click', () => loadBuiltin(false));

  /* Danh sách phân công có sẵn trên trang: mở trang là dùng được, không cần tải file.
     Muốn dùng bản khác thì "Chọn file khác". */
  const BUILTIN = { url: 'du-lieu/PCCT_CK1_2026-2027.xlsx', name: 'Phân công coi kiểm tra cuối kỳ I, năm học 2026–2027' };
  let pcctRequest = 0;
  async function loadBuiltin(quiet) {
    const request = ++pcctRequest;
    try {
      const res = await fetch(BUILTIN.url, { cache: 'no-cache' });
      if (!res.ok) throw new Error('HTTP ' + res.status);
      const f = new File([await res.arrayBuffer()], 'PCCT_CK1_2026-2027.xlsx');
      if (request === pcctRequest) await loadPcct(f, { builtin: true, quiet, request });
    } catch (e) {
      if (!quiet && request === pcctRequest) $('fileMsg').innerHTML = alertHtml('err', 'Không mở được danh sách có sẵn.', '<p>Thầy cô kiểm tra mạng rồi thử lại, hoặc chọn file Excel trên máy.</p>');
    }
  }

  async function loadPcct(f, opt = {}) {
    const request = opt.request || ++pcctRequest;
    const msg = $('fileMsg');
    msg.innerHTML = '';
    const miss = libsReady();
    if (miss.length) {
      msg.innerHTML = alertHtml('err', 'Trang chưa tải xong.', '<p>Thầy cô đợi vài giây rồi chọn lại file. Nếu vẫn lỗi, tải lại trang (F5).</p>');
      return;
    }
    drop.classList.add('busy');
    try {
      checkExcelFile(f);
      const bytes = await readFile(f);
      if (request !== pcctRequest) return;
      const data = BB.parse(bytes);
      state.data = data;
      state.ses = null;
      state.list = null;
      $('sessionSummary').hidden = true;
      $('dlMsg').replaceChildren();
      showFileInfo(f, data, !!opt.builtin);
      fillFilters(data);
      renderSessions();
      if (!state.ses) step(2);
      if (!opt.quiet && (window.matchMedia('(max-width: 820px)').matches || !state.ses)) goToStep(2);
      if (!opt.quiet) toast(opt.builtin ? 'Đang dùng danh sách phân công có sẵn.' : `Đã đọc file ${f.name}.`);
      applyShare();
    } catch (err) {
      if (request !== pcctRequest) return;
      msg.innerHTML = errorHtml(err, 'Không đọc được file phân công.');
      if (!state.data) step(1);
    } finally {
      if (request === pcctRequest) drop.classList.remove('busy');
    }
  }

  function showFileInfo(f, data, builtin) {
    $('drop').hidden = true;
    $('fileBox').hidden = false;
    $('fileName').textContent = builtin ? BUILTIN.name : f.name;
    $('fileNote').hidden = !builtin;
    $('fileBuiltin').hidden = builtin;
    const nDh = new Set(data.sessions.flatMap(s => s.dh)).size;
    $('fileStats').textContent = `${data.teachers.length} giáo viên · ${data.sessions.length} buổi kiểm tra · ${nDh} người điều hành`;
    $('ky').value = data.ky;
    $('groupBox').hidden = !data.group.length;
    $('groupCount').textContent = data.group.length;
    $('groupList').textContent = data.group.join(', ');
    const notes = [];
    if (!data.group.length) notes.push('Không thấy ô "ĐH-GS" nào trong file, nên trang chưa biết ai điều hành và trực đề. Thầy cô vẫn chọn buổi theo ngày được, rồi chỉnh nhiệm vụ ở bước 4.');
    const noDate = data.sessions.filter(s => !s.date).length;
    if (noDate) notes.push(`Có ${noDate} buổi không đọc được ngày. Thầy cô kiểm tra hàng ngày kiểm tra trong file (ví dụ 21/12/2026).`);
    const noKhoi = data.sessions.filter(s => !s.khoi).length;
    if (noKhoi) notes.push(`Có ${noKhoi} buổi chưa ghi khối (hàng K10, K11, K12 cuối bảng), nên biên bản sẽ không ghi khối và không lọc được học sinh hòa nhập.`);
    $('fileMsg').innerHTML = notes.length ? alertHtml('warn', 'Đã đọc file, có vài điểm cần xem lại', `<ul>${notes.map(n => `<li>${esc(n)}</li>`).join('')}</ul>`) : '';
  }

  /* ---------- Danh sách học sinh hòa nhập ---------- */
  $('hsFile').addEventListener('change', async e => {
    const f = e.target.files[0];
    e.target.value = '';
    if (f) loadHs(f);
  });
  // Đã nạp file: hiện thẻ file giống file phân công; chưa nạp: hiện nút chọn file
  function showHsBox(f) {
    const on = !!f;
    $('hsBox').hidden = !on;
    document.querySelector('.hs-row').hidden = on;
    if (on) $('hsName').textContent = f.name;
  }
  $('hsAgain').addEventListener('click', () => $('hsFile').click());
  let hsRequest = 0;
  $('hsClear').addEventListener('click', () => {
    hsRequest++;
    if (SYNC && !confirm('Xóa danh sách học sinh hòa nhập khỏi trang? Danh sách trên mạng cũng bị xóa, các máy khác sẽ không còn thấy.')) return;
    state.hshn = null;
    store.del('hshn');
    $('hsMsg').innerHTML = '';
    showHsBox(null);
    hsMarkLocal();
    toast(SYNC ? 'Đã xóa danh sách học sinh hòa nhập (trên máy này và trên mạng).' : 'Đã xóa file học sinh hòa nhập khỏi máy này.');
    $('hsFile').focus();
    if (state.list) renderOut();
    if (state.ses) renderRoomPlan();
  });

  async function loadHs(f) {
    const request = ++hsRequest;
    const msg = $('hsMsg');
    if (libsReady().length) {
      msg.innerHTML = alertHtml('err', 'Trang chưa tải xong.', '<p>Thầy cô đợi vài giây rồi chọn lại file.</p>');
      return;
    }
    try {
      checkExcelFile(f);
      const bytes = await readFile(f);
      if (request !== hsRequest) return;
      state.hshn = BB.parseHSHN(bytes);
      // Nhớ trên trình duyệt và lưu lên mạng (Google Sheet của trường) để máy nào mở trang cũng có sẵn
      const at = new Date().toISOString();
      const saved = store.set('hshn', { name: f.name, at, list: state.hshn });
      hsMarkLocal();
      msg.innerHTML = saved ? '' : alertHtml('warn', 'Đã đọc danh sách, nhưng trình duyệt chưa lưu được.', '<p>Danh sách mới dùng được trong lần mở trang này.</p>');
      showHsBox(f);
      hsStatsText(saved ? at : null);
      if (saved) toast(SYNC ? 'Đã đọc file học sinh hòa nhập, đang lưu lên mạng…' : 'Đã lưu file học sinh hòa nhập trên máy này.');
    } catch (err) {
      if (request !== hsRequest) return;
      msg.innerHTML = errorHtml(err, 'Không đọc được danh sách học sinh hòa nhập.');
    }
    if (state.list) renderOut();
    if (state.ses) renderRoomPlan();
  }
  const khoiOf = x => (String(x.lop).match(/^\d{1,2}/) || [''])[0];
  function hsStatsText(at) {
    const by = {};
    state.hshn.forEach(x => {
      const k = khoiOf(x);
      by[k] = (by[k] || 0) + 1;
    });
    const parts = Object.keys(by)
      .sort((a, b) => a - b)
      .map(k => `khối ${esc(k)}: ${by[k]} em`)
      .join(' · ');
    const d = at ? new Date(at) : null;
    const when = d && !isNaN(d) ? ` · nạp ngày ${BB.fmtShort(d)}` : '';
    $('hsStats').innerHTML = `${state.hshn.length} học sinh hòa nhập` + (parts ? ` · ${parts}` : '') + when + '<span id="hsSync"></span>';
  }
  function restoreHs() {
    const s = store.get('hshn', null);
    if (!s || !Array.isArray(s.list) || !s.list.length) {
      state.hshn = null;
      showHsBox(null);
      return;
    }
    state.hshn = s.list.filter(x => x && x.name && x.lop).map(x => ({ name: String(x.name), lop: String(x.lop), gv: x.gv && typeof x.gv === 'object' ? x.gv : {} }));
    if (!state.hshn.length) {
      state.hshn = null;
      return;
    }
    showHsBox({ name: String(s.name || 'Danh sách học sinh hòa nhập') });
    hsStatsText(s.at);
  }
  const hsOfSession = () => (state.hshn && state.ses && state.ses.khoi ? state.hshn.filter(x => khoiOf(x) === String(state.ses.khoi)) : []);

  /* =========================================================
     Bước 2 – chọn buổi
     ========================================================= */
  const lastName = n => n.split(' ').pop();
  function fillFilters(data) {
    const dhs = [...new Set(data.sessions.flatMap(s => s.dh))].sort((a, b) => lastName(a).localeCompare(lastName(b), 'vi') || a.localeCompare(b, 'vi'));
    $('dhSel').innerHTML = '<option value="">Tất cả</option>' + dhs.map(n => `<option>${esc(n)}</option>`).join('');
    const days = [...new Set(data.sessions.map(s => (s.date ? BB.fmtShort(s.date) : '')))].filter(Boolean);
    $('dateSel').innerHTML = '<option value="">Tất cả các ngày</option>' + days.map(d => `<option>${esc(d)}</option>`).join('');
    const saved = store.get('dh', '');
    $('dhSel').value = saved && dhs.includes(saved) ? saved : '';
  }

  function renderSessions() {
    const dh = $('dhSel').value,
      d = $('dateSel').value;
    const arr = state.data.sessions.filter(s => (!dh || s.dh.includes(dh)) && (!d || (s.date && BB.fmtShort(s.date) === d)));
    $('sesList').innerHTML = arr.length
      ? arr
          .map(
            s => `<button type="button" class="ses" data-id="${s.id}" aria-pressed="${!!(state.ses && state.ses.id === s.id)}">
      <span class="d">${esc(s.thu || (s.date ? BB.DAYS[s.date.getDay()] : ''))}${s.date ? ', ' + esc(BB.fmtShort(s.date)) : ''}</span>
      <span class="m">Buổi ${esc(s.buoi.toLowerCase())}${s.khoi ? ' · <span class="k">Khối ' + esc(s.khoi) + '</span>' : ''} · ${s.list.length} giáo viên</span>
      <span class="dh">Điều hành: ${esc(s.dh.join(', ') || 'chưa ghi')}</span></button>`,
          )
          .join('')
      : '<p class="empty">Không có buổi nào khớp. Thầy cô chọn "Tất cả" ở một trong hai ô trên.</p>';
    if (arr.length === 1 && (!state.ses || state.ses.id !== arr[0].id)) pick(arr[0].id);
  }
  $('dhSel').addEventListener('change', () => {
    store.set('dh', $('dhSel').value);
    renderSessions();
  });
  $('dateSel').addEventListener('change', renderSessions);
  $('sesList').addEventListener('click', e => {
    const b = e.target.closest('button[data-id]');
    if (b) pick(+b.dataset.id, true);
  });

  const sessionKey = ses => ses.date ? BB.fmtShort(ses.date) + ses.buoi : 'khong-ngay_' + ses.id + '_' + ses.buoi;
  // Cài đặt cũ có thể chứa giờ của buổi vừa xem. Lịch chính thức có bản chỉnh riêng theo đúng buổi và khối.
  const subjKeyOf = ses => officialFor(ses) ? 'lichChinhThuc_2026CK1_' + scheduleKey(ses) : 'subj_' + sessionKey(ses);
  const pinKeyOf = ses => 'pin_' + sessionKey(ses);
  const roomsKeyOf = ses => 'rooms_' + sessionKey(ses);
  const tkKeyOf = ses => 'tk_' + sessionKey(ses);
  const hdKeyOf = ses => 'hd_' + sessionKey(ses);
  const vangKeyOf = ses => 'vang_' + sessionKey(ses);
  function pick(id, byUser) {
    if (state.ses?.id === id) {
      if (byUser) goToStep(3);
      return;
    }
    state.ses = state.data.sessions.find(s => s.id === id);
    if (!state.ses) return;
    $('sessionSummary').textContent = state.ses.label.trim().replace(/^–\s*/, '');
    $('sessionSummary').hidden = false;
    queuePull(state.ses);
    $('rosterMsg').replaceChildren();
    $('dlMsg').replaceChildren();
    document.querySelectorAll('#sesList .ses').forEach(b => b.setAttribute('aria-pressed', String(+b.dataset.id === id)));
    const saved = store.get(subjKeyOf(state.ses), null);
    const official = officialFor(state.ses);
    state.subjects = Array.isArray(saved) && saved.length ? saved
      : official ? copySchedule(official) : [{ name: '', time: '' }, { name: '', time: '' }];
    // Môn đã lưu từ bản cũ (chưa có bốc thăm, ví dụ Hóa học khối 10, 11): gắn lại ca bốc thăm theo lịch chính thức
    if (official) {
      for (const o of official.filter(x => x.ca)) {
        const old = state.subjects.find(x => !x.ca && monKey(x.name) === monKey(o.name));
        if (old) Object.assign(old, { ca: o.ca, label: o.label });
      }
    }
    // Số phòng: buổi đã chỉnh tay thì giữ, chưa thì lấy theo danh sách số lượng học sinh của khối
    const roomsSaved = store.get(roomsKeyOf(state.ses), null);
    if (roomsSaved != null) $('rooms').value = clampInt(roomsSaved, 1, 80, 31);
    else if (khoiRooms(state.ses)) $('rooms').value = khoiRooms(state.ses);
    state.caPlan = store.get(caKeyOf(state.ses), {}) || {};
    prefillCa();
    state.sisoVangMon = '';
    $('assignBtn').textContent = 'Phân công tự động';
    renderSubjects();
    renderOfficialSchedule();
    renderSeatPlan();
    state.list = null;
    const thaySaved = store.get('thay_' + sessionKey(state.ses), {});
    state.thay = thaySaved && typeof thaySaved === 'object' ? thaySaved : {};
    Object.keys(state.thay).forEach(n => state.ses.list.some(t => t.name === n) || delete state.thay[n]);
    // Nhiệm vụ sửa tay (đổi phòng cho nhau…) nhớ theo buổi, có trong link mang sang máy khác
    state.commonOverrides = store.get('nhiemVu_' + sessionKey(state.ses), {}) || {};
    state.tk = store.get(tkKeyOf(state.ses), '') || '';
    // Thư ký hội đồng thi: buổi chưa nhập thì lấy tên nhập gần nhất (thường cả kỳ là một người)
    const hdSaved = store.get(hdKeyOf(state.ses), null);
    state.hd = (hdSaved == null ? store.get('hdLast', '') : hdSaved) || '';
    const vang = store.get(vangKeyOf(state.ses), {});
    state.vang = vang && typeof vang === 'object' ? vang : {};
    const kdSaved = store.get(kiemDemKeyOf(state.ses), {});
    state.kiemDem = kdSaved && typeof kdSaved === 'object' ? kdSaved : {};
    const pins = store.get(pinKeyOf(state.ses), {});
    state.pins = pins && typeof pins === 'object' ? pins : {};
    renderPins();
    loadSiSo();
    $('tkInp').value = state.tk;
    $('hdInp').value = state.hd;
    fillTeacherList();
    renderThayPre();
    tkHelp();
    $('s3Err').hidden = true;
    step(3);
    if (byUser) goToStep(3);
  }

  /* =========================================================
     Bước 3 – môn thi
     ========================================================= */
  function renderSubjects() {
    const one = state.subjects.length <= 1;
    $('subjects').innerHTML = state.subjects
      .map(
        (s, i) => `<div class="subj">
      ${s.ca ? `<span class="ca-label">${esc(s.label)} · Bốc thăm phòng gác</span>` : ''}
      <input aria-label="Môn thi ${i + 1}" data-i="${i}" data-k="name" value="${esc(s.name)}" placeholder="Ví dụ: Toán" autocomplete="off">
      <input aria-label="Giờ làm bài môn ${i + 1}" data-i="${i}" data-k="time" value="${esc(s.time)}" placeholder="Ví dụ: 7 giờ 30 – 9 giờ 00" autocomplete="off">
      <button type="button" class="btn btn-ghost del" data-del="${i}" aria-label="Xóa môn ${i + 1}" title="Xóa môn này"${one || s.ca ? ' disabled' : ''}>
        <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 6l12 12M18 6 6 18"/></svg></button></div>`,
      )
      .join('');
  }
  function saveSubjects() {
    if (!state.ses) return;
    store.set(subjKeyOf(state.ses), state.subjects);
    updateScheduleReset();
    renderRoomPlan();
    renderSeatPlan();
  }
  const namedSubjects = () => state.subjects.filter(s => s.name.trim());

  $('subjects').addEventListener('input', e => {
    const t = e.target;
    if (!t.dataset.k) return;
    state.subjects[+t.dataset.i][t.dataset.k] = t.value;
    saveSubjects();
    if (t.value.trim()) $('s3Err').hidden = true;
    if (state.list) {
      renderOut();
      if (state.subjects[+t.dataset.i].ca) renderCaPanel();
    } else renderSisoVang();
  });
  $('subjects').addEventListener('click', e => {
    const b = e.target.closest('[data-del]');
    if (!b || state.subjects.length <= 1) return;
    state.subjects.splice(+b.dataset.del, 1);
    renderSubjects();
    saveSubjects();
    if (state.list) renderOut();
    else renderSisoVang();
  });
  $('addSubj').addEventListener('click', () => {
    state.subjects.push({ name: '', time: '' });
    renderSubjects();
    saveSubjects();
    const inputs = $('subjects').querySelectorAll('input[data-k="name"]');
    inputs[inputs.length - 1].focus();
  });

  /* Vị trí hành lang: mỗi dòng "Tên: P.a–P.b" (phần phòng không bắt buộc).
     Chỉ xếp người gác những hành lang có phòng thi được dùng trong buổi (phòng đầu ≤ số phòng thi). */
  function hallLines() {
    return $('hall')
      .value.split('\n')
      .map(s => s.trim())
      .filter(Boolean)
      .map(line => {
        const m = /^(.*?)\s*:\s*(.*)$/.exec(line);
        const name = (m ? m[1] : line).trim();
        const nums = m ? (m[2].match(/\d+/g) || []).map(Number) : [];
        return { name, from: nums.length ? Math.min(...nums) : null, to: nums.length ? Math.max(...nums) : null };
      })
      .filter(h => h.name);
  }
  const hallways = () => hallLines().filter(h => h.from == null || h.from <= nRooms()).map(h => h.name);
  const nRooms = () => clampInt($('rooms').value, 1, 80, 31);
  const nSeats = () => clampInt($('seats').value, 4, 48, 24);

  function checkSubjects(subjects) {
    const keys = new Set();
    let message = subjects.length ? '' : 'Nhập ít nhất một môn thi.';
    for (const subject of subjects) {
      const key = BB.subjectId(subject).toLocaleLowerCase('vi');
      if (keys.has(key)) {
        message = `Môn “${subject.name.trim()}” đã có trong buổi thi. Mỗi môn chỉ nhập một lần để lưu đúng danh sách vắng và xuất đúng tệp Word.`;
        break;
      }
      keys.add(key);
    }
    const box = $('s3Err');
    box.hidden = !message;
    box.innerHTML = message ? `${ICON_WARN}<b>${esc(message)}</b>` : '';
    return !message;
  }

  function checkCaNames() {
    if (!caSubjects().some(s => !s.name.trim() || !s.time.trim())) return true;
    const box = $('s3Err');
    box.hidden = false;
    box.innerHTML = `${ICON_WARN}<b>Điền tên nhóm môn và giờ làm bài cho từng ca.</b>`;
    return false;
  }

  function doAssign(quiet) {
    const subj = namedSubjects();
    if (!checkSubjects(subj) || !checkCaNames()) {
      goToStep(3);
      $('subjects').querySelector('input').focus({ preventScroll: true });
      return false;
    }
    state.list = BB.autoAssign(state.ses, { subjects: subj.flatMap(s => s.ca ? s.name.split('/').map(name => ({ name })) : [s]), extraTrucDe: 0, rooms: nRooms(), hallways: hallways(), pins: state.pins });
    for (const teacher of state.list) {
      const saved = state.commonOverrides[keyOf(teacher.name)];
      if (typeof saved === 'string') teacher.task = saved;
    }
    renderTable();
    renderOut();
    if (quiet !== true) {
      step(5, 4);
      goToStep(4);
    }
    return true;
  }
  $('assignBtn').addEventListener('click', () => doAssign());

  /* ---------- Lịch kiểm tra chính thức cuối học kỳ I, năm học 2026–2027 ---------- */
  const officialSchedule = {
    '19/12/2026-Sáng-11': [
      { name: 'Toán', time: '07:15 – 08:45', present: '07:00', issue: '07:10' },
      { ca: 'hoa', label: 'Hóa học', name: 'Hóa học', time: '09:15 – 10:00', present: '09:00', issue: '09:10' },
    ],
    '19/12/2026-Chiều-10': [
      { name: 'Toán', time: '13:15 – 14:45', present: '13:00', issue: '13:10' },
      { ca: 'hoa', label: 'Hóa học', name: 'Hóa học', time: '15:15 – 16:00', present: '15:00', issue: '15:10' },
    ],
    '21/12/2026-Sáng-12': [
      { name: 'Ngữ văn', time: '07:30 – 09:00', present: '07:00', issue: '07:25' },
      { ca: '1', label: 'Ca 1', name: 'Vật lý / Địa lí / GDKT&PL', time: '09:20 – 10:05', present: '09:10', issue: '09:15' },
      { ca: '2', label: 'Ca 2', name: 'Lịch sử / Tin học / Sinh học / Công nghệ', time: '10:25 – 11:10', present: '10:15', issue: '10:20' },
    ],
    '21/12/2026-Chiều-11': [
      { name: 'Ngữ văn', time: '13:15 – 14:45', present: '13:00', issue: '13:10' },
      { name: 'Lịch sử', time: '15:15 – 16:00', present: '15:00', issue: '15:10' },
    ],
    '22/12/2026-Sáng-12': [
      { name: 'Toán', time: '07:30 – 09:00', present: '07:00', issue: '07:25' },
      { name: 'Tiếng Anh', time: '09:20 – 10:20', present: '09:10', issue: '09:15' },
      { ca: 'ghep', label: 'Lượt môn ghép', name: 'Hóa học / GDKT&PL / Địa lí / Sinh học', time: '10:35 – 11:20', present: '10:25', issue: '10:30' },
    ],
    '22/12/2026-Chiều-10': [
      { name: 'Ngữ văn', time: '13:15 – 14:45', present: '13:00', issue: '13:10' },
      { name: 'Lịch sử', time: '15:15 – 16:00', present: '15:00', issue: '15:10' },
    ],
    '23/12/2026-Sáng-11': [
      { name: 'Tiếng Anh', time: '07:15 – 08:15', present: '07:00', issue: '07:10' },
      { name: 'Vật lý / Địa lí', time: '08:45 – 09:30', present: '08:30', issue: '08:40' },
    ],
    '23/12/2026-Chiều-10': [
      { name: 'Tiếng Anh', time: '13:15 – 14:15', present: '13:00', issue: '13:10' },
      { name: 'Vật lý – Địa lí', time: '14:45 – 15:30', present: '14:30', issue: '14:40' },
    ],
  };
  const scheduleKey = ses => ses?.date ? [BB.fmtShort(ses.date), ses.buoi, ses.khoi].join('-') : '';
  const officialFor = ses => officialSchedule[scheduleKey(ses)];
  const hasOfficialCa = ses => officialFor(ses)?.some(subject => subject.ca);

  /* ---------- Số phòng thi và sĩ số từng phòng (tệp du-lieu/so-phong-thi-CK1-2026-2027.js) ---------- */
  const SPT = window.SO_PHONG_THI || null;
  const monKey = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[đĐ]/g, 'd')
    .toLowerCase().replace(/y/g, 'i').replace(/[^a-z0-9]/g, '');
  // { '1-12': 24, '13': 23 } -> { 1: 24, …, 13: 23 }
  function expandRooms(spec) {
    const out = {};
    for (const [k, v] of Object.entries(spec || {})) {
      const [a, b = a] = String(k).split('-').map(Number);
      for (let p = a; p <= b; p++) out[p] = (out[p] || 0) + (+v || 0);
    }
    return out;
  }
  const sumOf = obj => Object.values(obj || {}).reduce((t, v) => t + (+v || 0), 0);
  const khoiPlan = ses => (SPT && ses?.khoi && SPT.khoi?.[ses.khoi]) || null;
  const khoiRooms = ses => Object.keys(expandRooms(khoiPlan(ses)?.phong)).length;
  function monPlan(ses, name) {
    const list = ses?.khoi && SPT?.mon?.[ses.khoi];
    if (!list) return null;
    const found = Object.keys(list).find(m => monKey(m) === monKey(name));
    return found ? { name: found, ...list[found] } : null;
  }
  /* Phòng của một môn (hoặc một ca) trong buổi: { parts, sizes: {phòng: số HS}, rooms: [phòng], total, all } */
  function roomPlan(ses, subject) {
    const base = khoiPlan(ses);
    if (!base || !subject) return null;
    let parts, notes = [];
    if (subject.ca) {
      const ca = SPT.ca?.[scheduleKey(ses)]?.[subject.ca];
      if (!ca) return null;
      parts = (ca.mon || []).map(n => monPlan(ses, n)).filter(Boolean);
      notes = [...(ca.ghiChu || [])];
    } else {
      const m = monPlan(ses, subject.name);
      parts = [m || { name: 'Cả khối', phong: base.phong, hoaNhap: base.hoaNhap, phongHN: base.phongHN, all: true }];
    }
    const sizes = {};
    parts.forEach(p => {
      p.sizes = expandRooms(p.phong);
      for (const [r, n] of Object.entries(p.sizes)) sizes[r] = (sizes[r] || 0) + n;
      notes.push(...(p.ghiChu || []));
    });
    const rooms = Object.keys(sizes).map(Number).sort((a, b) => a - b);
    if (!rooms.length) return null;
    return { parts, sizes, rooms, total: sumOf(sizes), notes, all: parts.length === 1 && !!parts[0].all };
  }
  // Môn chung (không theo ca) chỉ thi ở một phần các phòng, ví dụ Tiếng Anh khối 12: 18/27 phòng
  function partialPlan(subject) {
    if (!subject || subject.ca) return null;
    const plan = roomPlan(state.ses, subject);
    return plan && !plan.all ? plan : null;
  }
  const hnText = hn => {
    if (!hn) return '';
    if (typeof hn === 'number') return `${hn} HSHN`;
    const parts = Object.entries(hn).map(([k, v]) => `${k} ${v}`);
    return parts.length ? `HSHN: ${parts.join(', ')}` : '';
  };
  /* Phòng có học sinh hòa nhập (ô tô màu trong danh sách): { phòng: { n, short, label } }.
     Danh sách không ghi số em thì lấy số HSHN của khối trong file hòa nhập (nếu có), không thì ghi "có HSHN". */
  function hnRoomsOf(subject) {
    const plan = roomPlan(state.ses, subject);
    const out = {};
    if (!plan) return out;
    for (const part of plan.parts) {
      for (const [room, v] of Object.entries(part.phongHN || {})) {
        if (plan.sizes[room] == null) continue;
        let n = v == null ? null : +v;
        if (n == null && part.all) n = hsOfSession().length || null;
        (out[room] ||= { items: [] }).items.push({ mon: part.all ? '' : part.name, n });
      }
    }
    for (const e of Object.values(out)) {
      e.n = e.items.every(i => i.n != null) ? e.items.reduce((t, i) => t + i.n, 0) : null;
      e.short = e.n != null ? `${e.n} HN` : 'Có HN';
      e.label = e.items.map(i => (i.mon ? i.mon + ' ' : '') + (i.n != null ? `${i.n} em` : 'có HSHN')).join(', ');
    }
    return out;
  }
  const hnRoomText = subject => Object.entries(hnRoomsOf(subject)).sort((a, b) => a[0] - b[0]).map(([p, e]) => `P.${p}: ${e.label}`).join(' · ');

  const roomSpan = spec => ranges(Object.keys(expandRooms(spec)).map(Number).sort((a, b) => a - b));

  function renderRoomPlan() {
    const box = $('roomPlan');
    const base = khoiPlan(state.ses);
    box.hidden = !base;
    if (!base) return;
    const want = khoiRooms(state.ses);
    const subjects = namedSubjects();
    const items = subjects.map(s => {
      const plan = roomPlan(state.ses, s);
      if (!plan) return `<li>${esc(slotName(s))}: <span class="rp-warn">chưa có số phòng trong danh sách</span></li>`;
      const head = `${esc(slotName(s))}: <b>${plan.rooms.length} phòng</b> (${esc(ranges(plan.rooms))}) · ${plan.total} HS`;
      const detail = plan.all ? '' : plan.parts.map(p =>
        `${esc(p.name)} ${esc(roomSpan(p.phong))} (${sumOf(p.sizes)} HS${p.hoaNhap ? ', ' + esc(hnText(p.hoaNhap)) : ''})`).join(' · ');
      const hn = hnRoomText(s);
      return `<li>${head}${detail ? `<small>${detail}</small>` : ''}${hn ? `<small class="rp-hn">Học sinh hòa nhập làm đề riêng · ${esc(hn)}</small>` : ''}</li>`;
    });
    const toHop = base.toHop ? Object.entries(base.toHop).map(([k, v]) => `${k} ${roomSpan({ [v]: 1 })}`).join(' · ') : '';
    const notes = [...new Set(subjects.flatMap(s => roomPlan(state.ses, s)?.notes || []))];
    const mismatch = nRooms() !== want;
    $('roomPlanText').innerHTML =
      `<b>Số phòng thi · Khối ${esc(state.ses.khoi)}: ${want} phòng, ${sumOf(expandRooms(base.phong))} học sinh</b>` +
      (toHop || base.hoaNhap ? `<p class="rp-note">${esc([toHop && 'Tổ hợp ' + toHop, hnText(base.hoaNhap)].filter(Boolean).join(' · '))}</p>` : '') +
      (items.length ? `<ul>${items.join('')}</ul>` : '') +
      notes.map(n => `<p class="rp-note">${esc(n)}</p>`).join('') +
      (mismatch ? `<p class="rp-note rp-warn">Ô Số phòng thi đang là ${nRooms()}, danh sách ghi ${want} phòng.</p>` : '');
    $('roomPlanApply').hidden = !mismatch && sisoMatchesPlan();
  }
  function sisoMatchesPlan() {
    const sizes = expandRooms(khoiPlan(state.ses)?.phong);
    const m = siSo();
    return Object.keys(sizes).every(p => String(m[p] || '') === String(sizes[p])) && Object.keys(m).length === Object.keys(sizes).length;
  }
  // Ca thi theo bốc thăm: phòng không có môn của ca thì "Không thi ca này", điền sẵn sĩ số. Không đè lựa chọn đã có.
  function prefillCa() {
    let changed = false;
    for (const subject of caSubjects()) {
      const plan = roomPlan(state.ses, subject);
      if (!plan) continue;
      const cells = (state.caPlan[subject.ca] ||= {});
      for (let room = 1; room <= nRooms(); room++) {
        const cell = (cells[room] ||= {});
        const inPlan = plan.sizes[room] != null;
        if (!cell.teacher && !inPlan) {
          cell.teacher = inactiveRoom;
          changed = true;
        }
        if (inPlan && !cell.size && cell.teacher !== inactiveRoom) {
          cell.size = String(plan.sizes[room]);
          changed = true;
        }
      }
    }
    if (changed && state.ses) store.set(caKeyOf(state.ses), state.caPlan);
  }
  $('roomPlanApply').addEventListener('click', () => {
    const base = khoiPlan(state.ses);
    if (!base) return;
    $('rooms').value = khoiRooms(state.ses);
    $('rooms').dispatchEvent(new Event('change'));
    const sizes = expandRooms(base.phong);
    fillSiSo(Object.fromEntries(Object.entries(sizes).map(([p, n]) => [p, String(n)])));
    prefillCa();
    if (state.list) renderTable();
    renderRoomPlan();
    toast(`Đã đặt ${khoiRooms(state.ses)} phòng và sĩ số từng phòng theo danh sách.`);
  });

  const copySchedule = schedule => schedule.map(subject => ({ ...subject }));
  const caSubjects = () => state.subjects.filter(s => s.ca);
  const caKeyOf = ses => 'bocTham_' + sessionKey(ses);
  const slotName = subject => (subject.label && subject.label !== subject.name ? subject.label + ' · ' + subject.name : subject.name);
  const canInvigilate = t => /^P\.\d+$/.test(t.task) || t.task === 'Văn phòng';
  const inactiveRoom = 'khong-thi';
  const caCell = (subject, room) => state.caPlan[subject.ca]?.[room] || {};

  function updateScheduleReset() {
    const schedule = officialFor(state.ses);
    const matches = schedule && schedule.length === state.subjects.length && schedule.every((subject, i) =>
      subject.name === state.subjects[i].name && subject.time === state.subjects[i].time);
    const button = $('useOfficialSchedule');
    button.hidden = !schedule || matches;
    button.textContent = 'Khôi phục lịch chính thức';
  }

  function renderOfficialSchedule() {
    const schedule = officialFor(state.ses);
    $('officialSchedule').hidden = !schedule;
    updateScheduleReset();
    if (!schedule) return;
    $('officialTimes').innerHTML = '<b>Lịch chính thức · ' + esc(state.ses.buoi + ' · Khối ' + state.ses.khoi) + '</b><ul>' + schedule.map(subject =>
      `<li>${esc(slotName(subject))} · Có mặt ${subject.present} · Phát đề ${subject.issue} · Làm bài ${subject.time}</li>`
    ).join('') + '</ul>';
    $('assignBtn').textContent = caSubjects().length ? 'Chuẩn bị phân công và nhập bốc thăm' : 'Phân công tự động';
  }

  $('useOfficialSchedule').addEventListener('click', () => {
    const schedule = officialFor(state.ses);
    if (!schedule || !confirm('Nạp các môn và giờ của lịch chính thức cho buổi này? Danh sách môn đang hiển thị sẽ được thay bằng lịch của trường.')) return;
    state.subjects = copySchedule(schedule);
    saveSubjects();
    prefillCa();
    renderSubjects();
    renderOfficialSchedule();
    state.list = null;
    step(3);
    renderSisoVang();
  });

  function caTeachers(list = listForWord()) {
    return list.filter(canInvigilate).sort((a, b) => a.name.localeCompare(b.name, 'vi'));
  }

  function inspectCa(subject, list = listForWord()) {
    const teachers = new Map(caTeachers(list).map(t => [keyOf(t.orig || t.name), t]));
    const rooms = new Map(), teacherRooms = new Map(), sizes = {};
    const missing = [], invalid = [];
    const names = new Set();
    let active = 0;
    for (let room = 1; room <= nRooms(); room++) {
      const cell = caCell(subject, room);
      if (cell.teacher === inactiveRoom) continue;
      active++;
      if (!cell.teacher) {
        missing.push(room);
        continue;
      }
      const teacher = teachers.get(cell.teacher);
      if (!teacher || names.has(keyOf(teacher.name))) {
        invalid.push(room);
        continue;
      }
      names.add(keyOf(teacher.name));
      rooms.set(room, teacher);
      teacherRooms.set(cell.teacher, room);
      if (cell.size) sizes[room] = cell.size;
    }
    return { active, rooms, teacherRooms, sizes, missing, invalid };
  }

  function caMovement() {
    const [first, second] = caSubjects();
    if (!second) return [];
    const one = inspectCa(first).teacherRooms;
    const two = inspectCa(second).teacherRooms;
    return caTeachers().map(t => {
      const key = keyOf(t.orig || t.name);
      const p1 = one.get(key), p2 = two.get(key);
      if (!p1 && !p2) return null;
      const movement = p1 && p2 ? (p1 === p2 ? 'Tiếp tục gác · giữ phòng' : 'Tiếp tục gác · đổi phòng')
        : p1 ? 'Về văn phòng sau ca 1' : 'Chờ tại văn phòng, lên phòng ca 2';
      return { name: t.orig ? t.name + ' (thay ' + t.orig + ')' : t.name, first: p1 ? 'P.' + p1 : 'Văn phòng',
        second: p2 ? 'P.' + p2 : 'Văn phòng', movement };
    }).filter(Boolean);
  }

  function renderCaPanel() {
    const subjects = caSubjects();
    $('caPanel').hidden = !subjects.length;
    $('commonTitle').hidden = !subjects.length;
    if (!subjects.length) return;
    $('caInstructions').textContent = 'Thư ký chọn giám thị theo phòng và ca đã bốc thăm. Nếu gác hai ca, chọn cùng tên ở cả hai ca. Phòng không hoạt động thì chọn “Không thi ca này”.';
    const grid = $('caGrid');
    grid.style.setProperty('--ca-count', subjects.length);
    const teachers = caTeachers();
    // Ô gõ tên có gợi ý (gõ không dấu, gõ một phần tên đều được); Enter để sang phòng kế tiếp
    const options = `<option value="Không thi ca này"></option>` + teachers.map(t => `<option value="${esc(t.name)}">${t.orig ? 'thay ' + esc(t.orig) + ' · ' : ''}${esc(t.task || '')}</option>`).join('');
    const heading = `<div class="ca-row ca-head"><b>Phòng</b>${subjects.map(s =>
      `<span><b>${esc(s.label)} · ${esc(s.time)}</b><small>${esc(s.name)}</small></span>`).join('')}</div>`;
    grid.innerHTML = heading + Array.from({ length: nRooms() }, (_, i) => {
      const room = i + 1;
      return `<div class="ca-row"><b>P.${room}</b>${subjects.map(s => {
        const cell = caCell(s, room);
        const label = esc(s.label + ' phòng ' + room);
        return `<div class="ca-cell"><span class="ca-col-label">${esc(s.label)}</span>
          <input class="ca-pick" data-ca="${s.ca}" data-room="${room}" list="caPeople" autocomplete="off" placeholder="Gõ tên giám thị" aria-label="Giám thị ${label}">
          <input data-ca-size="${s.ca}" data-room="${room}" aria-label="Sĩ số ${label}" inputmode="numeric"
            maxlength="3" placeholder="Sĩ số" value="${esc(cell.size || '')}"${cell.teacher === inactiveRoom ? ' disabled' : ''}>
        </div>`;
      }).join('')}</div>`;
    }).join('') + `<datalist id="caPeople">${options}</datalist>`;
    grid.querySelectorAll('input[data-ca]').forEach(inp => {
      const saved = state.caPlan[inp.dataset.ca]?.[inp.dataset.room]?.teacher || '';
      inp.value = caDisplay(saved, teachers);
      inp.classList.toggle('off', saved === inactiveRoom);
    });
    refreshCaStatus();
  }

  function caDisplay(key, teachers = caTeachers()) {
    if (!key) return '';
    if (key === inactiveRoom) return 'Không thi ca này';
    const t = teachers.find(x => keyOf(x.orig || x.name) === key);
    return t ? t.name : '';
  }
  // Từ chữ gõ vào ô ra mã giám thị: '' (trống), inactiveRoom, khóa tên; null nếu chưa rõ (kèm lý do)
  function caResolve(text) {
    const v = String(text || '').trim();
    if (!v) return { key: '' };
    if (/^không thi|^khong thi|^kt$/i.test(v.normalize('NFC'))) return { key: inactiveRoom };
    const teachers = caTeachers();
    const r = findName(v, teachers);
    if (r.hit) return { key: keyOf(r.hit.orig || r.hit.name), name: r.hit.name };
    return { key: null, why: r.many ? `Có ${r.many.length} người khớp: ${r.many.slice(0, 5).map(t => t.name).join(', ')}. Gõ thêm chữ cho rõ.` : `Không có “${v}” trong danh sách giám thị coi phòng của buổi (người gác hành lang, trực đề không có trong danh sách này).` };
  }
  function caProblems(subject, checked = inspectCa(subject)) {
    const problems = [];
    if (!checked.active) problems.push('chưa có phòng thi hoạt động');
    if (checked.missing.length) {
      const rooms = checked.missing.slice(0, 8).map(p => 'P.' + p).join(', ');
      problems.push('chưa có giám thị ở ' + rooms + (checked.missing.length > 8 ? ` và ${checked.missing.length - 8} phòng khác` : ''));
    }
    if (checked.invalid.length) problems.push('giám thị không còn trong danh sách hoặc bị trùng ở ' + checked.invalid.map(p => 'P.' + p).join(', '));
    return problems;
  }

  function refreshCaStatus() {
    const subjects = caSubjects();
    $('caGrid').querySelectorAll('input[aria-invalid]').forEach(el => el.removeAttribute('aria-invalid'));
    const summaries = subjects.map(subject => {
      const status = inspectCa(subject);
      const issues = caProblems(subject, status);
      status.invalid.forEach(room => {
        $('caGrid').querySelector(`input[data-ca="${subject.ca}"][data-room="${room}"]`)?.setAttribute('aria-invalid', 'true');
      });
      return `<li><b>${esc(subject.label)} · ${status.rooms.size}/${status.active} phòng đã có giám thị</b>${issues.length ? ' — ' + esc(issues.join('; ')) : ''}</li>`;
    });
    $('caStatus').innerHTML = '<ul class="help">' + summaries.join('') + '</ul>';
    $('caMovement').hidden = subjects.length !== 2;
    $('handoverBtn').hidden = subjects.length !== 2;
    const groups = new Map();
    for (const entry of caMovement()) {
      if (!groups.has(entry.movement)) groups.set(entry.movement, []);
      groups.get(entry.movement).push(entry);
    }
    $('caMovementList').innerHTML = [...groups].map(([movement, entries]) =>
      `<div><b>${esc(movement)} (${entries.length})</b><ul>${entries.map(entry =>
        `<li>${esc(entry.name)} · ${esc(entry.first)} → ${esc(entry.second)}</li>`).join('')}</ul></div>`
    ).join('') || '<p class="help">Danh sách hiện sau khi thư ký nhập kết quả bốc thăm.</p>';
  }

  // Enter trong ô giám thị: nhận tên rồi sang phòng kế tiếp còn trống của cùng ca
  $('caGrid').addEventListener('keydown', e => {
    const inp = e.target.closest('input[data-ca]');
    if (!inp || e.key !== 'Enter') return;
    e.preventDefault();
    inp.dispatchEvent(new Event('change', { bubbles: true }));
    const cells = [...$('caGrid').querySelectorAll(`input[data-ca="${CSS.escape(inp.dataset.ca)}"]`)];
    const next = cells.slice(cells.indexOf(inp) + 1).find(x => !x.value);
    if (next) next.focus();
  });
  $('caGrid').addEventListener('focusin', e => {
    const inp = e.target.closest('input[data-ca]');
    if (inp) inp.select();
  });
  $('caGrid').addEventListener('change', e => {
    const input = e.target;
    const ca = input.dataset.ca || input.dataset.caSize;
    const room = input.dataset.room;
    if (!ca || !room) return;
    const plan = state.caPlan[ca] ||= {};
    const cell = plan[room] ||= {};
    if (input.dataset.ca) {
      const r = caResolve(input.value);
      if (r.key === null) {
        toast(r.why, 'err');
        input.value = caDisplay(cell.teacher || '');
        input.focus();
        return;
      }
      const duplicate = Object.keys(plan).find(p => p !== room && +p <= nRooms() && plan[p].teacher === r.key);
      if (r.key && r.key !== inactiveRoom && duplicate) {
        toast(`${r.name} đã có ở P.${duplicate} trong cùng ca. Xóa tên ở phòng đó trước khi chuyển phòng.`, 'err');
        input.value = caDisplay(cell.teacher || '');
        return;
      }
      cell.teacher = r.key;
      input.value = caDisplay(r.key);
      input.classList.toggle('off', r.key === inactiveRoom);
      input.removeAttribute('aria-invalid');
      $('caGrid').querySelector(`input[data-ca-size="${ca}"][data-room="${room}"]`).disabled = r.key === inactiveRoom;
    } else {
      cell.size = input.value.replace(/\D/g, '').slice(0, 3);
      input.value = cell.size;
    }
    if (!store.set(caKeyOf(state.ses), state.caPlan)) toast('Trình duyệt chưa lưu được kết quả bốc thăm. Hãy giữ trang đang mở.', 'err');
    refreshCaStatus();
    renderOut();
  });

  $('handoverBtn').addEventListener('click', async () => {
    const subjects = caSubjects();
    if (!checkCaBeforeExport(subjects)) return;
    const button = $('handoverBtn');
    setBusy(button, true);
    try {
      const ctx = buildCtx();
      const file = BB.handoverName(ctx);
      download(file, await docx.Packer.toBlob(BB.buildHandover(ctx, subjects, caMovement())));
      toast('Đã tạo bảng điều động giám thị.');
    } catch (err) {
      exportFail(err);
      toast('Chưa tạo được bảng điều động giám thị.', 'err');
    } finally {
      setBusy(button, false);
    }
  });

  /* ---------- Tự chọn người gác hành lang, văn phòng ---------- */
  const isDh = t => /đh|điều hành/i.test(t.v);
  function renderPins() {
    if (!state.ses) return;
    // Điều hành và nhóm trực đề (TTCM) không gác hành lang, văn phòng: không đưa vào danh sách chọn
    const people = state.ses.list.filter(t => !isDh(t) && !t.dhGroup);
    const known = new Set(people.map(t => t.name));
    Object.keys(state.pins).forEach(n => known.has(n) || delete state.pins[n]);
    const btn = (t, k, label) =>
      `<button type="button" class="pin-btn${state.pins[t.name] === k ? ' on' : ''}" data-pin="${k}" data-name="${esc(t.name)}" aria-pressed="${state.pins[t.name] === k}">${label}</button>`;
    $('pinList').innerHTML = people
      .map(t => {
        // Có người gác thay: hiện tên người gác thật, ghi "thay …" bên dưới (lựa chọn vẫn gắn với dòng của người được thay)
        const th = state.thay[t.name];
        const who = th
          ? `${esc(th.name)}<small>${esc(th.to || 'chưa rõ môn')} · <span class="pin-thay">gác thay ${esc(t.name)}</span></small>`
          : `${esc(t.name)}<small>${esc(t.to)}</small>`;
        return `<div class="pin-row${state.pins[t.name] ? ' on' : ''}${th ? ' thay' : ''}"><span class="pin-name">${who}</span>${btn(t, 'HL', 'Hành lang')}${btn(t, 'VP', 'Văn phòng')}</div>`;
      })
      .join('');
    const v = Object.values(state.pins);
    const nH = v.filter(x => x === 'HL').length,
      nV = v.filter(x => x === 'VP').length,
      nPos = hallways().length;
    const need = pinNeed();
    $('pinCount').textContent = need
      ? `(cần ${need.hl} hành lang, ${need.vp} văn phòng · đã chọn ${nH} + ${nV})`
      : nH || nV ? `(đã chọn ${nH} hành lang, ${nV} văn phòng)` : '';
    renderPinNeed(need, nH, nV);
    let warn = '';
    if (nH > nPos) warn = `Thầy cô chọn ${nH} người gác hành lang nhưng chỉ có ${nPos} vị trí hành lang. ${nH - nPos} người sau sẽ ghi "Hành lang". Thêm vị trí ở mục Thông tin in trên biên bản nếu cần.`;
    const free = people.length - nH - nV;
    if (!warn && (nH || nV) && free < nRooms())
      warn = `Sau khi chọn, chỉ còn ${Math.max(free, 0)} người để coi ${nRooms()} phòng. Thầy cô bỏ bớt người đã chọn hoặc giảm số phòng.`;
    let box = $('pinWarn');
    if (!box) {
      box = document.createElement('div');
      box.id = 'pinWarn';
      $('pinList').after(box);
    }
    box.innerHTML = warn ? alertHtml('warn', 'Cần xem lại', `<p>${esc(warn)}</p>`) : '';
  }
  /* Số người cần cho hành lang và văn phòng trong buổi:
     tổng giáo viên − điều hành − trực đề − số phòng thi = số người còn lại;
     hành lang lấy theo số vị trí ở mục Thông tin in trên biên bản, còn lại làm văn phòng. */
  function pinNeed() {
    if (!state.ses || typeof BB === 'undefined') return null;
    const subjects = namedSubjects().flatMap(s => (s.ca ? s.name.split('/').map(name => ({ name })) : [s]));
    const base = BB.autoAssign(state.ses, { subjects, extraTrucDe: 0, rooms: 0, hallways: [], pins: {} });
    const dh = base.filter(t => t.task === 'ĐH-GS').length;
    const td = base.filter(t => /^Trực đề/.test(t.task)).length;
    const total = base.length;
    const rooms = nRooms();
    const spare = total - dh - td - rooms;
    const pos = hallways().length;
    const hl = Math.max(0, Math.min(pos, spare));
    return { total, dh, td, rooms, spare, pos, hl, vp: Math.max(0, spare - hl) };
  }
  function renderPinNeed(need, nH, nV) {
    const box = $('pinNeed');
    if (!need) {
      box.innerHTML = '';
      return;
    }
    const cls = (got, want) => (got === want ? ' ok' : got > want ? ' over' : '');
    const lack = need.spare < 0
      ? `<p class="need over">Thiếu ${-need.spare} người để coi đủ ${need.rooms} phòng: không còn ai cho hành lang, văn phòng. Thầy cô thêm người gác (người gác thay ngoài file) hoặc giảm số phòng.</p>`
      : need.spare > need.pos && need.pos === 0 ? '<p>Chưa có vị trí hành lang nào ở mục Thông tin in trên biên bản, nên mọi người còn lại làm văn phòng.</p>' : '';
    box.innerHTML =
      `<div>Buổi này có <b>${need.total} giáo viên</b>: ${need.dh} điều hành, ${need.td} trực đề, ${need.rooms} người coi ${need.rooms} phòng → còn <b>${Math.max(0, need.spare)} người</b> cho hành lang – văn phòng.</div>` +
      `<div class="need-row"><span class="need${cls(nH, need.hl)}">Hành lang: cần ${need.hl} (${need.pos} vị trí có phòng thi P.1–P.${need.rooms}) · đã chọn ${nH}</span>` +
      `<span class="need${cls(nV, need.vp)}">Văn phòng: cần ${need.vp} · đã chọn ${nV}</span></div>` +
      (nH + nV && nH + nV < Math.max(0, need.spare) ? `<p class="help">Còn ${need.spare - nH - nV} chỗ chưa chọn: trang tự chọn thêm (ưu tiên GDTC, Tin, GDQP).</p>` : '') +
      lack;
  }
  $('pinList').addEventListener('click', e => {
    const b = e.target.closest('button[data-pin]');
    if (!b) return;
    const name = b.dataset.name,
      k = b.dataset.pin;
    if (state.pins[name] === k) delete state.pins[name];
    else state.pins[name] = k;
    store.set(pinKeyOf(state.ses), state.pins);
    renderPins();
    const again = $('pinList').querySelector(`button[data-pin="${k}"][data-name="${CSS.escape(name)}"]`);
    if (again) again.focus();
    if (state.list && doAssign(true)) {
      const shown = state.thay[name] ? `${state.thay[name].name} (thay ${name})` : name;
      toast(state.pins[name] ? `${shown}: ${k === 'HL' ? 'gác hành lang' : 'văn phòng'}. Đã phân công lại.` : `Đã bỏ chọn ${shown}. Đã phân công lại.`);
    }
  });
  $('hall').addEventListener('change', renderPins);
  $('rooms').addEventListener('change', renderPins);
  $('reassign').addEventListener('click', () => {
    state.commonOverrides = {};
    store.del('nhiemVu_' + sessionKey(state.ses));
    if (doAssign(true)) toast(caSubjects().length ? 'Đã phân công lại các môn thi chung.' : 'Đã phân công lại từ đầu.');
  });

  /* =========================================================
     Bước 4 – bảng phân công
     ========================================================= */
  function taskOptions() {
    const o = ['ĐH-GS', ...namedSubjects().map(s => 'Trực đề ' + BB.subjKey(s.name)), 'Trực đề'];
    for (let i = 1; i <= nRooms(); i++) o.push('P.' + i);
    return [...new Set([...o, ...hallways(), 'Văn phòng', 'Dự phòng', 'Coi phòng HSHN'])];
  }
  const GROUPS = ['Điều hành – trực đề', 'Coi kiểm tra tại phòng', 'Hành lang – văn phòng – khác'];

  function renderTable() {
    const opts = taskOptions();
    const rows = BB.ordered(state.list);
    const dupe = dupeKeys();
    const count = {};
    state.list.forEach(t => (count[t.task] = (count[t.task] || 0) + 1));
    let lastG = -1,
      html = '';
    rows.forEach((t, i) => {
      const g = BB.groupOf(t.task);
      if (g !== lastG) {
        html += `<tr class="g"><td colspan="6">${GROUPS[g]}</td></tr>`;
        lastG = g;
      }
      const o = opts.includes(t.task) ? opts : [t.task, ...opts];
      const bad = !t.task || (/^P\.\d+$/.test(t.task) && count[t.task] > 1) || (/^P\.(\d+)$/.test(t.task) && +t.task.slice(2) > nRooms());
      const th = state.thay[t.name];
      const twice = dupe.has(keyOf(th ? th.name : t.name));
      const cls = [(bad || twice) && 'bad', th && 'sub'].filter(Boolean).join(' ');
      html += `<tr${cls ? ` class="${cls}"` : ''}><td>${i + 1}</td><td class="n">${th ? `<s>${esc(t.name)}</s> <span class="sub-tag">Gác thay: ${esc(th.name)}</span>` : esc(t.name)}</td>${toCell(t, th)}<td class="v" data-l="Trong file">${esc(t.v)}</td>
        <td class="task"><select data-idx="${t.idx}" aria-label="Nhiệm vụ của ${esc(t.name)}">${o.map(x => `<option${x === t.task ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></td>
        <td class="thay" data-l="Người gác thay"><input list="thayList" data-thay="${esc(t.name)}" value="${th ? esc(th.name) : ''}" placeholder="Không có" autocomplete="off" aria-label="Người gác thay cho ${esc(t.name)}"></td></tr>`;
    });
    $('pcTable').tBodies[0].innerHTML = html;
    fillTeacherList();
    fillThayList();
    renderStats();
    renderHv();
    renderCaPanel();
    renderThayPre();
    renderThuBai();
    tkHelp();
  }
  function renderThuBai() {
    const box = $('thuBaiBox');
    const subjects = namedSubjects();
    box.hidden = !state.list || !subjects.length;
    if (box.hidden) return;
    const ctxBase = buildCtx();
    let people = 0;
    $('thuBaiList').innerHTML = subjects.map(s => {
      const ctx = exportContext(ctxBase, s, commonSubjects(), hvIsOn());
      const rows = BB.ordered(ctx.list).filter(t => t.thuBai);
      const nRoom = new Set(ctx.list.filter(t => /^P\.\d+$/.test(t.task)).map(t => t.task)).size;
      const kd = kdOf(s);
      const id = esc(BB.subjectId(s));
      people = Math.max(people, rows.length);
      const body = !nRoom
        ? `<li>${s.ca ? 'Nhập kết quả bốc thăm phòng gác của ca này thì trang chia phòng kiểm đếm.' : 'Chưa có phòng nào có giám thị.'}</li>`
        : rows.map(t => {
            const k = esc(keyOf(t.name));
            const manual = kd.tay[keyOf(t.name)] != null;
            return `<li><span>${esc(t.name)}${t.orig ? ` <small>(thay ${esc(t.orig)})</small>` : ''}</span>
              <input class="kd-in${manual ? ' tay' : ''}" data-kd-subj="${id}" data-kd-name="${k}" value="${esc(t.thuBai === '—' ? '' : t.thuBai)}" placeholder="P.1–3" aria-label="Phòng kiểm đếm của ${esc(t.name)}" title="Sửa phòng rồi bấm Enter; xóa trống để trang tự chia lại">
              <button type="button" class="kd-del" data-kd-del="${id}|${k}" aria-label="Bỏ ${esc(t.name)} khỏi kiểm đếm" title="Bỏ người này khỏi kiểm đếm">×</button></li>`;
          }).join('') || '<li>Buổi này chưa có người làm văn phòng.</li>';
      const removed = ctx.kiemDemBo.length
        ? `<p class="kd-bo">Đã bỏ: ${ctx.kiemDemBo.map(t => `<button type="button" class="kd-add" data-kd-add="${id}|${esc(keyOf(t.name))}" title="Thêm lại vào kiểm đếm">+ ${esc(t.name)}</button>`).join(' ')}</p>` : '';
      const thieu = ctx.kiemDemThieu.length ? `<p class="kd-warn">Chưa có người kiểm đếm: ${esc(ranges(ctx.kiemDemThieu))}</p>` : '';
      const reset = kd.bo.length || Object.keys(kd.tay).length || kd.them.length ? `<button type="button" class="btn btn-ghost btn-sm" data-kd-reset="${id}">Chia lại tự động</button>` : '';
      const counting = new Set(rows.map(t => keyOf(t.name)));
      const addable = BB.ordered(ctx.list).filter(t => !counting.has(keyOf(t.name)) && !/^ĐH/.test(t.task));
      const addRow = nRoom ? `<div class="kd-more"><input list="kdPeople_${id}" data-kd-new="${id}" placeholder="Gõ tên giáo viên thu bài thêm" aria-label="Thêm giáo viên kiểm đếm bài môn ${esc(slotName(s).trim())}">
        <datalist id="kdPeople_${id}">${addable.map(t => `<option value="${esc(t.name)}">${esc(t.task)}</option>`).join('')}</datalist>
        <button type="button" class="btn btn-primary btn-sm" data-kd-new-btn="${id}">+ Thêm người thu bài</button></div>` : '';
      return `<div class="thu-subj"><b>${esc(slotName(s).trim().toUpperCase())}</b> <small>${nRoom} phòng · ${rows.length} người kiểm đếm</small><ul>${body}</ul>${thieu}${removed}${addRow}${reset}</div>`;
    }).join('');
    $('thuBaiCount').textContent = people ? `(${people} người kiểm đếm)` : '';
  }

  function saveKiemDem() {
    if (state.ses) store.set(kiemDemKeyOf(state.ses), state.kiemDem || {});
    renderThuBai();
  }
  const kdSubject = id => namedSubjects().find(s => BB.subjectId(s) === id);
  $('thuBaiList').addEventListener('change', e => {
    const inp = e.target.closest('input[data-kd-subj]');
    if (!inp) return;
    const s = kdSubject(inp.dataset.kdSubj);
    if (!s) return;
    const kd = kdOf(s);
    const v = inp.value.trim();
    if (v) kd.tay[inp.dataset.kdName] = v;
    else delete kd.tay[inp.dataset.kdName];
    saveKiemDem();
    toast(v ? 'Đã sửa phòng kiểm đếm; các phòng còn lại chia đều cho người khác.' : 'Đã bỏ sửa tay, trang tự chia lại.');
  });
  $('thuBaiList').addEventListener('keydown', e => {
    if (e.key === 'Enter' && e.target.closest('input[data-kd-subj]')) {
      e.preventDefault();
      e.target.blur();
    }
    if (e.key === 'Enter' && e.target.closest('input[data-kd-new]')) {
      e.preventDefault();
      addKdPerson(e.target.dataset.kdNew);
    }
  });
  // Bổ sung giáo viên thu bài / kiểm đếm: chọn bất kỳ ai trong buổi (gõ không dấu cũng được)
  function addKdPerson(id) {
    const s = kdSubject(id);
    const inp = $('thuBaiList').querySelector(`input[data-kd-new="${CSS.escape(id)}"]`);
    if (!s || !inp) return;
    const ctx = exportContext(buildCtx(), s, commonSubjects(), hvIsOn());
    const people = ctx.list.filter(t => !/^ĐH/.test(t.task));
    const r = findName(inp.value, people);
    if (!r.hit) {
      toast(r.many ? `Có ${r.many.length} người khớp: ${r.many.slice(0, 5).map(t => t.name).join(', ')}. Gõ thêm chữ cho rõ.` : 'Không thấy giáo viên này trong buổi. Chọn tên trong danh sách gợi ý.', 'err');
      inp.focus();
      return;
    }
    const k = keyOf(r.hit.name);
    const kd = kdOf(s);
    kd.bo = kd.bo.filter(n => n !== k);
    if (!kd.them.includes(k)) kd.them.push(k);
    saveKiemDem();
    toast(`Đã thêm ${r.hit.name} vào kiểm đếm bài; các phòng được chia lại.`);
    const again = $('thuBaiList').querySelector(`input[data-kd-new="${CSS.escape(id)}"]`);
    if (again) again.focus();
  }
  $('thuBaiList').addEventListener('click', e => {
    const del = e.target.closest('[data-kd-del]'),
      add = e.target.closest('[data-kd-add]'),
      reset = e.target.closest('[data-kd-reset]');
    const addNew = e.target.closest('[data-kd-new-btn]');
    if (addNew) return addKdPerson(addNew.dataset.kdNewBtn);
    if (del) {
      const [id, name] = del.dataset.kdDel.split('|');
      const kd = kdOf(kdSubject(id));
      if (kd.them.includes(name)) kd.them = kd.them.filter(n => n !== name);
      else if (!kd.bo.includes(name)) kd.bo.push(name);
      delete kd.tay[name];
      saveKiemDem();
      toast('Đã bỏ khỏi kiểm đếm; phòng được chia lại cho người khác.');
    } else if (add) {
      const [id, name] = add.dataset.kdAdd.split('|');
      const kd = kdOf(kdSubject(id));
      kd.bo = kd.bo.filter(n => n !== name);
      saveKiemDem();
    } else if (reset) {
      const all = (state.kiemDem ||= {});
      delete all[reset.dataset.kdReset];
      saveKiemDem();
      toast('Đã chia lại tự động.');
    }
  });

  /* ---------- Hoán vị phòng coi giữa các môn trong cùng buổi ---------- */
  // Bật sẵn. Môn đầu coi theo cột Nhiệm vụ; các môn sau mỗi giám thị dời sang phòng khác theo vòng tròn.
  // (dùng var + hàm để gọi được cả khi trang vừa mở, trước khi tới dòng này)
  var hvOn;
  function hvIsOn() {
    if (hvOn === undefined) hvOn = store.get('hoanvi', true) !== false;
    return hvOn;
  }
  function hvActive() {
    return hvIsOn() && commonSubjects().length > 1;
  }
  const commonSubjects = () => namedSubjects().filter(s => !s.ca);
  function renderHv() {
    const subj = commonSubjects();
    const show = !!state.list && subj.length > 1;
    $('hvBox').hidden = !show;
    $('pcTable').querySelectorAll('.hv').forEach(x => x.remove());
    if (!show) return;
    $('hvChk').checked = hvIsOn();
    const names = subj.map(x => x.name.trim().toUpperCase());
    const roomT = state.list.filter(t => /^P\.\d+$/.test(t.task)).sort((a, b) => +a.task.slice(2) - +b.task.slice(2));
    const R = roomT.length;
    if (!hvIsOn()) {
      $('hvNote').textContent = `Đang tắt: mỗi giám thị coi cùng một phòng cho cả ${subj.length} môn.`;
      return;
    }
    if (R < 2) {
      $('hvNote').textContent = 'Cần ít nhất 2 phòng thì mới đổi phòng giữa các môn được.';
      return;
    }
    const lists = subj.map((_, i) => BB.rotateRooms(state.list, i, subj.length));
    const first = roomT[0];
    const parts = names.slice(1).map((n, k) => {
      const to = lists[k + 1].find(x => x.idx === first.idx).task;
      return `${n}: người coi ${first.task} ở môn ${names[0]} sang ${to}, các phòng khác dời tương tự theo vòng tròn`;
    });
    $('hvNote').textContent =
      `${names[0]}: coi theo cột Nhiệm vụ. ${parts.join('. ')}.` +
      (R < subj.length ? ' Số phòng ít hơn số môn nên có người phải coi lại phòng cũ.' : ' Không ai coi lại phòng đã coi ở môn khác.');
    const byIdx = lists.slice(1).map(l => new Map(l.map(x => [x.idx, x.task])));
    $('pcTable')
      .querySelectorAll('select[data-idx]')
      .forEach(sel => {
        const idx = +sel.dataset.idx;
        const t = state.list.find(x => x.idx === idx);
        if (!t || !/^P\.\d+$/.test(t.task)) return;
        const sm = document.createElement('small');
        sm.className = 'hv';
        sm.textContent = names.slice(1).map((n, k) => `${n}: ${byIdx[k].get(idx)}`).join(' · ');
        sel.after(sm);
      });
  }
  $('hvChk').addEventListener('change', e => {
    hvOn = e.target.checked;
    store.set('hoanvi', hvOn);
    renderHv();
    renderOut();
    toast(hvOn ? 'Đã bật đổi phòng giám thị giữa các môn.' : 'Đã tắt đổi phòng: giám thị coi cùng phòng cho mọi môn.');
  });

  function renderStats() {
    const list = state.list,
      rooms = nRooms();
    const by = g => list.filter(t => BB.groupOf(t.task) === g);
    const roomsCovered = new Set(list.map(t => t.task).filter(x => /^P\.\d+$/.test(x) && +x.slice(2) <= rooms)).size;
    const stat = (n, label, bad) => `<div class="stat${bad ? ' bad' : ''}"><b>${n}</b><span>${label}</span></div>`;
    $('stats').innerHTML =
      stat(list.length, 'giáo viên trong buổi') +
      stat(list.filter(t => /^ĐH/.test(t.task)).length, 'điều hành') +
      stat(list.filter(t => /^Trực đề/.test(t.task)).length, 'trực đề') +
      stat(`${roomsCovered}/${rooms}`, 'phòng có người coi', roomsCovered < rooms) +
      stat(by(2).length, 'hành lang, văn phòng, khác') +
      (Object.keys(state.thay).length ? stat(Object.keys(state.thay).length, 'người gác thay') : '');
    const w = BB.validate(list, rooms);
    // phòng vượt quá số phòng hiện tại (khi giảm số phòng sau khi phân công)
    list.forEach(t => {
      const m = /^P\.(\d+)$/.exec(t.task);
      if (m && +m[1] > rooms) w.push(`${t.name} đang coi ${t.task}, vượt quá số phòng (${rooms}).`);
    });
    // một người không thể làm hai nhiệm vụ trong cùng buổi (ví dụ gác thay trong khi đã có phân công)
    const seen = {};
    listForWord().forEach(t => (seen[keyOf(t.name)] = [...(seen[keyOf(t.name)] || []), t]));
    Object.values(seen)
      .filter(a => a.length > 1)
      .forEach(a =>
        w.push(
          `${a[0].name} đang gác ${a.length} chỗ cùng lúc: ${a.map(t => (t.task || 'chưa có nhiệm vụ') + (t.orig ? ` (gác thay cho ${t.orig})` : '')).join(', ')}. Một người chỉ gác một chỗ trong buổi; ${a.some(t => t.orig) ? 'thầy cô chọn người gác thay khác' : 'tên này có hai dòng trong file phân công, thầy cô sửa lại file hoặc nhập người gác thay ở một trong hai dòng'}.`
        )
      );
    $('warn').innerHTML = w.length
      ? alertHtml('warn', 'Phân công còn chỗ cần sửa', `<ul>${w.map(x => `<li>${esc(x)}</li>`).join('')}</ul><p>Sửa ở cột Nhiệm vụ, hoặc bấm "Phân lại từ đầu".</p>`)
      : alertHtml('ok', `Đủ ${rooms} phòng, mỗi phòng một giáo viên.`, `<p>${list.length} giáo viên đều đã có nhiệm vụ.</p>`);
    return w;
  }

  /* ---------- Người gác thay ---------- */
  // Danh sách gợi ý: mọi giáo viên trong file, kèm tổ. Vẫn gõ được tên người không có trong file.
  function fillTeacherList() {
    const dl = $('gvList');
    if (!state.data || dl.dataset.n === String(state.data.teachers.length)) return;
    dl.innerHTML = state.data.teachers.map(t => `<option value="${esc(t.name)}">${esc(t.to)}</option>`).join('');
    dl.dataset.n = String(state.data.teachers.length);
    // danh sách môn (tổ) có trong file, để chọn môn cho người gác thay ngoài file
    const tos = [...new Set(state.data.teachers.map(t => t.to).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'vi'));
    $('toList').innerHTML = tos.map(x => `<option value="${esc(x)}"></option>`).join('');
  }
  const keyOf = x => BB.norm(String(x).normalize('NFC')).toLowerCase();
  // Tên (đã chuẩn hóa) của người gác cùng lúc hai chỗ trong buổi, sau khi tính người gác thay
  function dupeKeys() {
    const n = {};
    listForWord().forEach(t => (n[keyOf(t.name)] = (n[keyOf(t.name)] || 0) + 1));
    return new Set(Object.keys(n).filter(k => n[k] > 1));
  }
  // Người này đang bận gì trong buổi (trừ dòng của chính người được gác thay `orig`)? Không bận thì trả về ''.
  function busyAs(name, orig) {
    const k = keyOf(name);
    const own = (state.list || state.ses.list).find(t => keyOf(t.name) === k);
    if (own) {
      if (state.thay[own.name]) return `có tên trong buổi này (${own.task || 'chưa có nhiệm vụ'}) và đang nhờ ${state.thay[own.name].name} gác thay`;
      return `đang có nhiệm vụ ${own.task || 'trong buổi này'}`;
    }
    const other = Object.keys(state.thay).find(o => o !== orig && keyOf(state.thay[o].name) === k);
    if (other) {
      const t = (state.list || state.ses.list).find(x => x.name === other);
      return `đang gác thay cho ${other}${t && t.task ? ` (${t.task})` : ''}`;
    }
    return '';
  }
  // Gợi ý ở cột Người gác thay: chỉ người trong file chưa có nhiệm vụ và chưa gác thay ai trong buổi này
  function fillThayList() {
    const people = state.list || state.ses?.list;
    if (!state.data || !people) return;
    const busy = new Set([...people.map(t => keyOf(t.name)), ...Object.values(state.thay).map(x => keyOf(x.name))]);
    const free = state.data.teachers.filter(t => !busy.has(keyOf(t.name)));
    const seen = new Set();
    $('thayList').innerHTML = free
      .filter(t => !seen.has(keyOf(t.name)) && seen.add(keyOf(t.name)))
      .map(t => `<option value="${esc(t.name)}">${esc(t.to ? t.to + ', chưa có nhiệm vụ' : 'chưa có nhiệm vụ')}</option>`)
      .join('');
  }
  // Ô Tổ: có người gác thay thì ghi môn của người gác thay.
  // Người gác thay có trong file: lấy môn trong file. Không có trong file: thầy cô gõ hoặc chọn môn.
  function toCell(t, th) {
    if (!th) return `<td data-l="Tổ">${esc(t.to)}</td>`;
    if (th.inFile) return `<td data-l="Tổ" class="to-sub">${esc(th.to)}</td>`;
    return `<td data-l="Tổ" class="to-sub"><input class="to-in" list="toList" data-thay-to="${esc(t.name)}" value="${esc(th.to)}" placeholder="Gõ môn" autocomplete="off" aria-label="Môn của ${esc(th.name)}"></td>`;
  }
  function setThay(orig, raw, toRaw) {
    const name = BB.norm(String(raw).normalize('NFC')).replace(/\s*\(.*\)$/, '');
    const prev = state.thay[orig];
    if (keyOf(prev ? prev.name : '') === keyOf(name)) return; // không đổi gì
    if (!name || keyOf(name) === keyOf(orig)) {
      if (state.thay[orig]) toast(`Đã bỏ người gác thay cho ${orig}.`);
      delete state.thay[orig];
    } else {
      // Một người chỉ gác một chỗ: không nhận người đã có nhiệm vụ hoặc đang gác thay người khác
      const why = busyAs(name, orig);
      if (why) {
        const shown = (state.data.teachers.find(t => keyOf(t.name) === keyOf(name)) || Object.values(state.thay).find(x => keyOf(x.name) === keyOf(name)) || { name }).name;
        toast(`${shown} ${why}, nên không gác thay cho ${orig} được. Thầy cô chọn người chưa có nhiệm vụ trong buổi.`, 'err');
        const inp = state.list ? $('pcTable').querySelector(`input[data-thay="${CSS.escape(orig)}"]`) : $('thayName');
        if (inp) {
          inp.value = prev ? prev.name : '';
          inp.focus();
        }
        return;
      }
      const inFile = state.data.teachers.find(t => keyOf(t.name) === keyOf(name));
      const to = BB.norm(toRaw || '');
      state.thay[orig] = inFile ? { name: inFile.name, to: inFile.to, inFile: true } : { name, to, inFile: false };
      const th = state.thay[orig];
      toast(inFile || to ? `${th.name} (${th.to || 'chưa rõ môn'}) gác thay cho ${orig}.` : `${th.name} gác thay cho ${orig}. Thầy cô gõ môn của người này ở ${toRaw == null ? "cột Tổ của bảng phân công" : "ô Tổ / môn"}.`);
    }
    saveThay();
    if (state.list) {
      renderTable();
      renderOut();
    }
    renderThayPre();
    renderPins();
  }
  function saveThay() {
    if (state.ses) store.set('thay_' + sessionKey(state.ses), state.thay);
  }
  $('pcTable').addEventListener('change', e => {
    const toIn = e.target.closest('input[data-thay-to]');
    if (toIn) {
      const th = state.thay[toIn.dataset.thayTo];
      if (th) th.to = BB.norm(toIn.value);
      saveThay();
      renderOut();
      renderThayPre();
      return;
    }
    const inp = e.target.closest('input[data-thay]');
    if (inp) {
      setThay(inp.dataset.thay, inp.value);
      return;
    }
    const s = e.target.closest('select[data-idx]');
    if (!s) return;
    const t = state.list.find(x => x.idx === +s.dataset.idx);
    if (t) {
      const old = t.task;
      const want = s.value;
      // Đổi phòng cho nhau: chọn phòng / vị trí hành lang đang có người thì hai người đổi nhiệm vụ cho nhau
      const single = /^P\.\d+$/.test(want) || hallways().includes(want) || /^ĐH|^Trực đề /.test(want);
      const other = single && want !== old ? state.list.find(x => x !== t && x.task === want) : null;
      t.task = want;
      if (other) {
        other.task = old;
        const nm = x => (state.thay[x.name] ? state.thay[x.name].name : x.name);
        toast(`Đã đổi cho nhau: ${nm(t)} → ${want}, ${nm(other)} → ${old || 'chưa có nhiệm vụ'}.`);
      }
      state.commonOverrides[keyOf(t.name)] = t.task;
      if (other) state.commonOverrides[keyOf(other.name)] = other.task;
      store.set('nhiemVu_' + sessionKey(state.ses), state.commonOverrides);
    }
    renderTable();
    renderOut();
    const again = $('pcTable').querySelector(`select[data-idx="${s.dataset.idx}"]`);
    if (again) again.focus();
  });

  /* ---------- Giáo viên đã báo nhờ gác thay: nhập ở bước 3, trước khi phân công ---------- */
  function renderThayPre() {
    if (!state.ses) return;
    const people = state.ses.list.filter(t => !isDh(t)).slice().sort((a, b) => lastName(a.name).localeCompare(lastName(b.name), 'vi') || a.name.localeCompare(b.name, 'vi'));
    $('thayOrigList').innerHTML = people
      .filter(t => !state.thay[t.name])
      .map(t => `<option value="${esc(t.name)}">${esc(t.to || '')}</option>`).join('');
    const entries = Object.entries(state.thay);
    $('thayCount').textContent = entries.length ? `(${entries.length} người)` : '';
    $('thayPreList').innerHTML = entries.length
      ? entries.map(([orig, th]) => {
          const task = state.list?.find(t => t.name === orig)?.task;
          return `<li><span><b>${esc(th.name)}</b>${th.to ? ` <small>(${esc(th.to)})</small>` : ''} gác thay <b>${esc(orig)}</b>${task ? ` <small>· ${esc(task)}</small>` : ''}</span>
            <button type="button" class="btn btn-ghost btn-sm" data-thay-del="${esc(orig)}" aria-label="Bỏ người gác thay cho ${esc(orig)}">Bỏ</button></li>`;
        }).join('')
      : '<li class="empty">Chưa có ai báo nhờ gác thay trong buổi này.</li>';
    fillThayList();
  }
  /* Gõ nhanh: so tên không phân biệt dấu, hoa thường; gõ một phần tên (ví dụ "hieu") cũng tìm được nếu chỉ có một người khớp */
  const plain = x => keyOf(x).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd');
  function findName(typed, people) {
    const raw = BB.norm(String(typed).normalize('NFC')).replace(/\s*\(.*\)$/, '');
    if (!raw) return { none: true };
    const exact = people.find(t => keyOf(t.name) === keyOf(raw));
    if (exact) return { hit: exact };
    const q = plain(raw);
    const same = people.filter(t => plain(t.name) === q);
    if (same.length === 1) return { hit: same[0] };
    const words = q.split(' ');
    const many = people.filter(t => {
      const n = plain(t.name);
      return n.endsWith(' ' + q) || n.includes(q) || words.every(w => n.split(' ').includes(w));
    });
    if (many.length === 1) return { hit: many[0] };
    return many.length ? { many } : { none: true, raw };
  }
  const sessionPeople = () => (state.ses ? state.ses.list.filter(t => !isDh(t) && !state.thay[t.name]) : []);
  function resolveOrig() {
    const r = findName($('thayOrig').value, sessionPeople());
    if (r.hit) {
      $('thayOrig').value = r.hit.name;
      return r.hit.name;
    }
    if (r.many) toast(`Có ${r.many.length} người khớp: ${r.many.slice(0, 5).map(t => t.name).join(', ')}${r.many.length > 5 ? '…' : ''}. Gõ thêm chữ cho rõ.`, 'err');
    else toast($('thayOrig').value.trim() ? `Không có “${$('thayOrig').value.trim()}” trong buổi này (hoặc đã có người gác thay).` : 'Gõ tên giáo viên được phân công trước.', 'err');
    $('thayOrig').focus();
    return '';
  }
  function resolveSub() {
    const typed = $('thayName').value.trim();
    if (!typed) return { err: 'Gõ tên người gác thay.' };
    const all = state.data ? state.data.teachers : [];
    const busy = new Set([...(state.list || state.ses.list).map(t => keyOf(t.name)), ...Object.values(state.thay).map(x => keyOf(x.name))]);
    const free = findName(typed, all.filter(t => !busy.has(keyOf(t.name))));
    if (free.hit) return { name: free.hit.name };
    if (free.many) return { err: `Có ${free.many.length} người khớp: ${free.many.slice(0, 5).map(t => t.name).join(', ')}${free.many.length > 5 ? '…' : ''}. Gõ thêm chữ cho rõ.` };
    const r = findName(typed, all);
    if (r.hit) return { name: r.hit.name };
    if (r.many) return { err: `Có ${r.many.length} người khớp: ${r.many.slice(0, 5).map(t => t.name).join(', ')}${r.many.length > 5 ? '…' : ''}. Gõ thêm chữ cho rõ.` };
    return { name: typed }; // người ngoài file
  }
  $('thayOrig').addEventListener('keydown', e => {
    if (e.key !== 'Enter') return;
    e.preventDefault();
    if (resolveOrig()) $('thayName').focus();
  });
  $('thayOrig').addEventListener('change', () => {
    const r = findName($('thayOrig').value, sessionPeople());
    if (r.hit) $('thayOrig').value = r.hit.name;
  });
  $('thayAdd').addEventListener('click', () => {
    const orig = resolveOrig();
    if (!orig) return;
    const sub = resolveSub();
    if (sub.err) {
      toast(sub.err, 'err');
      $('thayName').focus();
      return;
    }
    setThay(orig, sub.name, $('thayTo').value);
    if (!state.thay[orig]) return; // không nhận (người này đang bận trong buổi)
    $('thayOrig').value = '';
    $('thayName').value = '';
    $('thayTo').value = '';
    $('thayOrig').focus();
  });
  $('thayName').addEventListener('keydown', e => {
    if (e.key === 'Enter') {
      e.preventDefault();
      $('thayAdd').click();
    }
  });
  $('thayPreList').addEventListener('click', e => {
    const b = e.target.closest('[data-thay-del]');
    if (b) setThay(b.dataset.thayDel, '');
  });

  /* ---------- Mang dữ liệu một buổi sang máy khác bằng đường link ----------
     Không có máy chủ: mọi thứ thầy cô đã nhập cho buổi được nén vào phần sau dấu # của link.
     Mở link trên máy khác là trang ghi lại vào trình duyệt của máy đó rồi mở đúng buổi. */
  const SHARE_PARAM = 'buoi=';
  const shareKeys = ses => ({
    mon: subjKeyOf(ses),
    thay: 'thay_' + sessionKey(ses),
    pin: pinKeyOf(ses),
    tk: tkKeyOf(ses),
    hd: hdKeyOf(ses),
    vang: vangKeyOf(ses),
    phong: roomsKeyOf(ses),
    siso: sisoKeyOf(ses),
    boc: caKeyOf(ses),
    nv: 'nhiemVu_' + sessionKey(ses),
    kd: kiemDemKeyOf(ses),
  });
  const b64url = bytes => {
    let str = '';
    for (let i = 0; i < bytes.length; i += 0x8000) str += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(str).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  };
  const unb64url = str => Uint8Array.from(atob(str.replace(/-/g, '+').replace(/_/g, '/')), c => c.charCodeAt(0));
  const pipeBytes = async (bytes, stream) => new Uint8Array(await new Response(new Blob([bytes]).stream().pipeThrough(stream)).arrayBuffer());
  async function encodeShare(obj) {
    const raw = new TextEncoder().encode(JSON.stringify(obj));
    if (typeof CompressionStream === 'function') {
      try {
        return 'z' + b64url(await pipeBytes(raw, new CompressionStream('deflate-raw')));
      } catch (e) {}
    }
    return 'j' + b64url(raw);
  }
  async function decodeShare(code) {
    let bytes = unb64url(code.slice(1));
    if (code[0] === 'z') bytes = await pipeBytes(bytes, new DecompressionStream('deflate-raw'));
    return JSON.parse(new TextDecoder().decode(bytes));
  }
  const isEmptyVal = v => v == null || v === '' || (typeof v === 'object' && !Array.isArray(v) && !Object.keys(v).length);
  const sesName = ses => ses.label.trim().replace(/^–\s*/, '');

  async function makeShareLink(btn) {
    if (!state.ses) {
      toast('Chọn buổi ở bước 2 trước.', 'err');
      return;
    }
    const d = {};
    for (const [k, key] of Object.entries(shareKeys(state.ses))) {
      const v = store.get(key, null);
      if (!isEmptyVal(v)) d[k] = v;
    }
    const url = location.origin + location.pathname + '#' + SHARE_PARAM + (await encodeShare({ v: 1, b: sessionKey(state.ses), d }));
    const out = btn.parentElement.querySelector('.share-out');
    out.hidden = false;
    out.value = url;
    let copied = false;
    try {
      await navigator.clipboard.writeText(url);
      copied = true;
    } catch (e) {}
    out.focus();
    out.select();
    toast(copied ? 'Đã sao chép link. Dán vào Zalo hoặc email gửi cho chính mình, sáng mai mở link trên laptop.' : 'Chưa tự sao chép được: thầy cô chọn đường link bên dưới rồi bấm Ctrl + C.');
  }
  document.querySelectorAll('.share-btn').forEach(b => b.addEventListener('click', () => makeShareLink(b)));
  document.querySelectorAll('.share-out').forEach(inp => inp.addEventListener('focus', () => inp.select()));

  let pendingShare = null;
  {
    const i = location.hash.indexOf(SHARE_PARAM);
    if (i >= 0) pendingShare = location.hash.slice(i + SHARE_PARAM.length);
  }
  async function applyShare() {
    if (!pendingShare || !state.data) return;
    const code = pendingShare;
    pendingShare = null;
    history.replaceState(null, '', location.pathname + location.search);
    let pkg;
    try {
      pkg = await decodeShare(code);
      if (!pkg || typeof pkg.d !== 'object') throw new Error('bad');
    } catch (e) {
      toast('Đường link bị thiếu hoặc hỏng. Thầy cô sao chép lại đủ cả đường link rồi mở lại.', 'err');
      return;
    }
    const ses = state.data.sessions.find(x => sessionKey(x) === pkg.b);
    if (!ses) {
      toast('File phân công đang mở không có buổi thi trong link. Thầy cô chọn đúng file phân công rồi mở lại link.', 'err');
      pendingShare = code;
      return;
    }
    const keys = shareKeys(ses);
    const had = ['thay', 'tk', 'boc', 'vang', 'pin'].some(k => !isEmptyVal(store.get(keys[k], null)));
    if (had && !confirm(`Máy này đã có dữ liệu buổi ${sesName(ses)}. Thay bằng dữ liệu trong link?`)) return;
    for (const [k, key] of Object.entries(keys)) {
      if (k in pkg.d) store.set(key, pkg.d[k]);
      else store.del(key);
    }
    if (pkg.d.hd) store.set('hdLast', pkg.d.hd);
    $('dhSel').value = '';
    $('dateSel').value = ses.date ? BB.fmtShort(ses.date) : '';
    state.ses = null;
    renderSessions();
    state.ses = null;
    pick(ses.id, true);
    const n = Object.keys(pkg.d.thay || {}).length;
    toast(`Đã nhận dữ liệu buổi ${sesName(ses)} từ link${n ? `, có ${n} người gác thay` : ''}.`);
  }

  /* ---------- Lưu dữ liệu lên Google Sheet (đồng bộ giữa các máy) + lưu ra file dự phòng ----------
     Mỗi buổi là 1 dòng trên Google Sheet (cùng gói dữ liệu với link mang sang máy khác).
     Mở buổi: lấy bản trên mạng nếu mới hơn bản trên máy. Sửa gì: 1,5 giây sau tự lưu lên mạng. */
  const SYNC = window.DONG_BO && window.DONG_BO.url ? window.DONG_BO : null;
  const sync = { timer: null, retry: null, busy: false, again: false, applying: false, skipPull: false };
  const hhmm = ms => new Date(ms).toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' });
  function sharePayload(ses) {
    const d = {};
    for (const [k, key] of Object.entries(shareKeys(ses))) {
      const v = store.get(key, null);
      if (!isEmptyVal(v)) d[k] = v;
    }
    return d;
  }
  function setSync(text, kind) {
    const el = $('syncStatus');
    el.hidden = !text;
    el.textContent = text;
    el.dataset.kind = kind || '';
    $('syncInfo').textContent = SYNC
      ? (text || 'Dữ liệu từng buổi tự lưu lên Google Sheet của trường; mở trang ở máy khác vẫn thấy.')
      : 'Dữ liệu đang lưu trên trình duyệt của máy này. Nên bấm "Lưu toàn bộ dữ liệu ra file" để dự phòng.';
    $('syncInfo').dataset.kind = kind || '';
  }
  async function syncCall(params, body) {
    const url = SYNC.url + (body ? '' : '?' + new URLSearchParams({ ...params, ma: SYNC.ma }).toString());
    const res = await fetch(url, body ? { method: 'POST', body: JSON.stringify({ ...body, ma: SYNC.ma }) } : {});
    const j = await res.json();
    if (!j.ok) throw new Error(j.err || 'loi');
    return j;
  }
  storeHooks.push(k => {
    if (!SYNC || sync.applying || sync.picking || !state.ses) return;
    if (!Object.values(shareKeys(state.ses)).includes(k)) return;
    try {
      localStorage.setItem('bbct_syncLocal_' + sessionKey(state.ses), String(Date.now()));
    } catch (e) {}
    clearTimeout(sync.timer);
    sync.timer = setTimeout(pushNow, 1500);
    setSync('Đang lưu lên mạng…', 'wait');
  });
  async function pushNow() {
    const ses = state.ses;
    if (!SYNC || !ses) return;
    if (sync.busy) {
      sync.again = true;
      return;
    }
    sync.busy = true;
    clearTimeout(sync.retry);
    const sk = sessionKey(ses);
    try {
      const by = [$('hdInp')?.value, $('tkInp')?.value].filter(Boolean).join(' / ');
      const j = await syncCall(null, { action: 'set', key: sk, by, data: { v: 1, b: sk, d: sharePayload(ses) } });
      store.set('syncAt_' + sk, j.at);
      try {
        localStorage.setItem('bbct_syncLocal_' + sk, '0');
      } catch (e) {}
      if (state.ses === ses) setSync(`Đã lưu lên mạng lúc ${hhmm(j.at)}`, 'ok');
    } catch (e) {
      if (state.ses === ses) setSync('Chưa lưu lên mạng được (kiểm tra kết nối). Dữ liệu vẫn giữ trên máy này, trang sẽ tự thử lại.', 'err');
      sync.retry = setTimeout(pushNow, 30000);
    } finally {
      sync.busy = false;
      if (sync.again) {
        sync.again = false;
        pushNow();
      }
    }
  }
  function queuePull(ses) {
    if (!SYNC) return setSync('', '');
    if (sync.skipPull) {
      sync.skipPull = false;
      return;
    }
    setSync('Đang kiểm tra dữ liệu đã lưu trên mạng…', 'wait');
    // Lúc mở buổi trang tự ghi vài giá trị mặc định: không tính là "đã sửa" để không đè bản trên mạng
    sync.picking = true;
    setTimeout(() => {
      sync.picking = false;
      pullFor(ses);
    }, 0);
  }
  async function pullFor(ses) {
    const sk = sessionKey(ses);
    let j;
    try {
      j = await syncCall({ action: 'get', key: sk });
    } catch (e) {
      if (state.ses === ses) setSync('Chưa kết nối được nơi lưu trên mạng. Trang vẫn dùng dữ liệu trên máy này.', 'err');
      return;
    }
    if (state.ses !== ses) return;
    const syncedAt = +store.get('syncAt_' + sk, 0) || 0;
    const localAt = +(localStorage.getItem('bbct_syncLocal_' + sk) || 0);
    const hasLocal = Object.keys(sharePayload(ses)).length > 0;
    if (j.found && j.at > syncedAt && !(localAt > j.at)) {
      // bản trên mạng mới hơn: lấy về máy này rồi mở lại buổi
      sync.applying = true;
      for (const [k, key] of Object.entries(shareKeys(ses))) {
        if (j.data?.d && k in j.data.d) store.set(key, j.data.d[k]);
        else store.del(key);
      }
      store.set('syncAt_' + sk, j.at);
      sync.skipPull = true;
      state.ses = null;
      pick(ses.id);
      sync.applying = false;
      setSync(`Đã lấy dữ liệu lưu trên mạng${j.by ? ' (' + j.by + ')' : ''} lúc ${hhmm(j.at)}`, 'ok');
      toast(`Đã lấy dữ liệu buổi này đã lưu trên mạng lúc ${hhmm(j.at)}.`);
    } else if ((!j.found && hasLocal) || localAt > (j.at || 0)) {
      pushNow();
    } else {
      setSync(j.found ? `Đã lưu lên mạng lúc ${hhmm(j.at)}` : 'Buổi này chưa có dữ liệu trên mạng; sửa gì trang sẽ tự lưu.', 'ok');
    }
  }
  window.addEventListener('online', () => {
    if (SYNC && state.ses && +(localStorage.getItem('bbct_syncLocal_' + sessionKey(state.ses)) || 0) > 0) pushNow();
    if (SYNC && +(localStorage.getItem('bbct_hshnLocal') || 0) > 0) hsPush();
  });

  /* Danh sách học sinh hòa nhập lưu lên mạng (dùng chung mọi buổi, mọi máy).
     Danh sách có thể dài nên cắt thành nhiều phần: khóa "hshn#0", "hshn#1"… và khóa "hshn" ghi tên file, số phần. */
  const HS_KEY = '__hshn__',
    HS_PART = 20000;
  const hsSyncRetry = { t: null, busy: false, again: false };
  function hsNote(text, kind) {
    const el = $('hsSync');
    if (el) {
      el.textContent = text ? ' · ' + text : '';
      el.className = kind === 'err' ? 'hs-sync-err' : kind === 'ok' ? 'hs-sync-ok' : '';
    }
  }
  function hsMarkLocal() {
    if (!SYNC) return;
    try {
      localStorage.setItem('bbct_hshnLocal', String(Date.now()));
    } catch (e) {}
    hsNote('đang lưu lên mạng…', 'wait');
    hsPush();
  }
  async function hsPush() {
    if (!SYNC) return;
    if (hsSyncRetry.busy) {
      hsSyncRetry.again = true;
      return;
    }
    hsSyncRetry.busy = true;
    clearTimeout(hsSyncRetry.t);
    try {
      const rec = store.get('hshn', null);
      const by = [$('hdInp')?.value, $('tkInp')?.value].filter(Boolean).join(' / ');
      let meta;
      if (rec && Array.isArray(rec.list) && rec.list.length) {
        const json = JSON.stringify(rec.list);
        const parts = [];
        for (let i = 0; i < json.length; i += HS_PART) parts.push(json.slice(i, i + HS_PART));
        for (let i = 0; i < parts.length; i++) await syncCall(null, { action: 'set', key: HS_KEY + '#' + i, by, data: parts[i] });
        meta = { name: rec.name || '', at: rec.at || '', n: parts.length };
      } else meta = { deleted: true };
      const j = await syncCall(null, { action: 'set', key: HS_KEY, by, data: meta });
      store.set('hshnSyncAt', j.at);
      try {
        localStorage.setItem('bbct_hshnLocal', '0');
      } catch (e) {}
      hsNote(meta.deleted ? '' : `đã lưu lên mạng lúc ${hhmm(j.at)}`, 'ok');
      if (!meta.deleted) toast('Đã lưu danh sách học sinh hòa nhập lên mạng.');
    } catch (e) {
      hsNote('chưa lưu lên mạng được, trang sẽ tự thử lại', 'err');
      hsSyncRetry.t = setTimeout(hsPush, 30000);
    } finally {
      hsSyncRetry.busy = false;
      if (hsSyncRetry.again) {
        hsSyncRetry.again = false;
        hsPush();
      }
    }
  }
  async function hsPull() {
    if (!SYNC) return;
    const pending = +(localStorage.getItem('bbct_hshnLocal') || 0) > 0;
    const local = store.get('hshn', null);
    let j;
    try {
      j = await syncCall({ action: 'get', key: HS_KEY });
    } catch (e) {
      if (state.hshn) hsNote('chưa kết nối được nơi lưu trên mạng, đang dùng bản trên máy này', 'err');
      return;
    }
    const syncedAt = +store.get('hshnSyncAt', 0) || 0;
    if (j.found && j.at > syncedAt && !pending) {
      const m = j.data || {};
      if (m.deleted) {
        store.del('hshn');
      } else {
        let json = '';
        try {
          for (let i = 0; i < (m.n || 0); i++) {
            const p = await syncCall({ action: 'get', key: HS_KEY + '#' + i });
            if (!p.found || typeof p.data !== 'string') throw new Error('thieu');
            json += p.data;
          }
          const list = JSON.parse(json);
          if (!Array.isArray(list)) throw new Error('sai');
          store.set('hshn', { name: m.name || 'Danh sách học sinh hòa nhập', at: m.at || '', list });
        } catch (e) {
          if (state.hshn) hsNote('chưa lấy được bản trên mạng, đang dùng bản trên máy này', 'err');
          return;
        }
      }
      store.set('hshnSyncAt', j.at);
      restoreHs();
      if (state.hshn) hsNote(`đã lấy từ mạng${j.by ? ' (' + j.by + ')' : ''}`, 'ok');
      if (state.list) renderOut();
      if (state.ses) renderRoomPlan();
      if (!m.deleted && state.hshn) toast('Đã lấy danh sách học sinh hòa nhập lưu trên mạng.');
    } else if (pending || (!j.found && local && Array.isArray(local.list) && local.list.length)) {
      hsPush();
    } else if (state.hshn && j.found) {
      hsNote('đã lưu trên mạng', 'ok');
    }
  }

  // Lưu toàn bộ dữ liệu ra file / mở lại từ file (dự phòng, không cần mạng)
  $('backupSave').addEventListener('click', () => {
    const all = {};
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.startsWith('bbct_')) all[k] = localStorage.getItem(k);
    }
    const blob = new Blob([JSON.stringify({ app: 'bien-ban-coi-kiem-tra', saved: new Date().toISOString(), data: all })], { type: 'application/json' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    const d = new Date();
    a.download = `Du_lieu_bien_ban_${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}_${String(d.getHours()).padStart(2, '0')}${String(d.getMinutes()).padStart(2, '0')}.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
    toast(`Đã lưu ${Object.keys(all).length} mục dữ liệu ra file. Gửi file này qua Zalo hoặc lưu vào Drive để dự phòng.`);
  });
  $('backupFile').addEventListener('change', async e => {
    const f = e.target.files[0];
    e.target.value = '';
    if (!f) return;
    try {
      const pkg = JSON.parse(await f.text());
      if (!pkg || pkg.app !== 'bien-ban-coi-kiem-tra' || typeof pkg.data !== 'object') throw new Error('bad');
      const n = Object.keys(pkg.data).length;
      if (!confirm(`Mở file dữ liệu lưu lúc ${new Date(pkg.saved).toLocaleString('vi-VN')} (${n} mục)? Dữ liệu cùng tên trên máy này sẽ được thay bằng dữ liệu trong file.`)) return;
      for (const [k, v] of Object.entries(pkg.data)) if (k.startsWith('bbct_')) localStorage.setItem(k, v);
      toast('Đã mở dữ liệu từ file. Trang đang tải lại…');
      setTimeout(() => location.reload(), 900);
    } catch (err) {
      toast('File này không phải file dữ liệu của trang Biên bản coi kiểm tra.', 'err');
    }
  });
  setSync('', '');

  /* ---------- Ô số, cài đặt ---------- */
  function restoreSettings() {
    $('school').value = store.get('school', $('school').value);
    // Danh sách hành lang cũ (6 vị trí, chưa tách dãy trước/sau khu B) đổi sang sơ đồ mới: khu B 6 vị trí, khu C 3 vị trí
    const OLD_HALLS = [
      'HL C – Lầu 1\nHL C – Lầu 2\nHL C – Lầu 3\nHL B – Lầu 1\nHL B – Lầu 2\nHL – Trệt',
      'HL B – Lầu 1 trước\nHL B – Lầu 1 sau\nHL B – Lầu 2 trước\nHL B – Lầu 2 sau\nHL B – Lầu 3 trước\nHL B – Lầu 3 sau\nHL C – Lầu 1\nHL C – Lầu 2\nHL C – Lầu 3',
    ];
    const savedHall = store.get('hall', null);
    if (savedHall && OLD_HALLS.includes(savedHall.replace(/\r/g, '').trim())) store.del('hall');
    $('hall').value = store.get('hall', $('hall').value);
    $('rooms').value = clampInt(store.get('rooms', 31), 1, 80, 31);
    $('seats').value = clampInt(store.get('seats', 24), 4, 48, 24);
    const sf = store.get('seatFile', null);
    state.seatFile = sf && Array.isArray(sf.rows) && sf.rows.length && sf.cols ? sf : null;
    const m = store.get('seatMode', 'zz');
    $('seatMode').value = BB.SEAT_MODES.includes(m) ? m : 'zz';
    $('seatRotate').checked = store.get('seatRotate', true) !== false;
    seatPreview();
  }
  /* ---------- Cách đánh số chỗ ngồi ---------- */
  const seatMode = () => (BB.SEAT_MODES.includes($('seatMode').value) ? $('seatMode').value : 'zz');
  /* Môn sau trong buổi đổi sang kiểu đánh số đơn giản khác, dễ nhớ, dễ ghi số lên bàn:
     hàng ngang ↔ dãy dọc (ngang cùng chiều ↔ dọc từ trên xuống, zíc-zắc ngang ↔ zíc-zắc dọc); môn 3, 4 dùng hai kiểu còn lại. */
  const SEAT_LABEL = { zz: 'hàng ngang zíc-zắc', ngang: 'hàng ngang cùng chiều', doc: 'dãy dọc từ trên xuống', doczz: 'dãy dọc zíc-zắc' };
  const SEAT_PAIR = { zz: 'doczz', doczz: 'zz', ngang: 'doc', doc: 'ngang' };
  const SEAT_ALT = { zz: 'ngang', ngang: 'zz', doc: 'doczz', doczz: 'doc' };
  const seatRotateOn = () => $('seatRotate').checked;
  const seatStepFor = subject => (seatRotateOn() && subject ? Math.max(0, namedSubjects().findIndex(s => BB.subjectId(s) === BB.subjectId(subject))) : 0);
  const seatModeFor = subject => {
    const first = seatMode();
    return [first, SEAT_PAIR[first], SEAT_ALT[first], SEAT_PAIR[SEAT_ALT[first]]][seatStepFor(subject) % 4];
  };
  function renderSeatPlan() {
    if ($('seatPrev').childElementCount) renderSeatMore();
    const subj = namedSubjects();
    const box = $('seatPlan');
    if (state.seatFile || !seatRotateOn() || subj.length < 2) {
      box.innerHTML = state.seatFile && subj.length > 1 && seatRotateOn() ? '<li>Đang dùng file sơ đồ có sẵn nên mọi môn in cùng sơ đồ đó.</li>' : '';
      return;
    }
    box.innerHTML = subj.map(s => `<li>${esc(slotName(s).trim() || 'Môn chưa đặt tên')}: ${SEAT_LABEL[seatModeFor(s)]}</li>`).join('');
  }
  // Xem trước sơ đồ của các môn sau (bên cạnh sơ đồ môn 1)
  function renderSeatMore() {
    let box = $('seatPrevMore');
    if (!box) {
      box = document.createElement('div');
      box.id = 'seatPrevMore';
      box.className = 'seat-more';
      $('seatPrev').after(box);
    }
    const subj = namedSubjects();
    if (state.seatFile || !seatRotateOn() || subj.length < 2) {
      box.innerHTML = '';
      return;
    }
    const mini = (g, title) => `<div class="seat-prev"><b class="sp-title">${esc(title)}</b><div class="sp-board">BẢNG</div>` +
      g.map(r => `<div class="sp-row">${r.map((v, c) => `<span class="${v ? '' : 'e'}${c === 2 ? ' gap' : ''}">${v || ''}</span>`).join('')}</div>`).join('') + '</div>';
    box.innerHTML = subj.slice(1).map((s, k) => mini(BB.seatGrid(nSeats(), seatModeFor(s)), `Môn ${k + 2}: ${slotName(s).trim()}`)).join('');
  }
  $('seatRotate').addEventListener('change', () => {
    store.set('seatRotate', seatRotateOn());
    seatPreview();
    if (state.list) renderOut();
    toast(seatRotateOn() ? 'Môn sau sẽ đổi cách đánh số báo danh.' : 'Mọi môn dùng cùng một cách đánh số.');
  });
  function seatPreview() {
    renderSeatPlan();
    const F = state.seatFile;
    $('seatMode').disabled = !!F;
    $('seatFileClear').hidden = !F;
    if (F) {
      $('seatPrev').innerHTML = F.rows
        .map(
          r =>
            `<div class="sp-row">${r
              .map(c => {
                const board = /bảng|bục/i.test(c.t);
                const w = 30 * c.span + 4 * (c.span - 1);
                return `<span class="${c.t ? (board ? 'b' : '') : 'e'}" style="width:${w}px" title="${esc(c.t)}">${esc(c.t.length > 4 && !board ? c.t.slice(0, 3) + '…' : c.t)}</span>`;
              })
              .join('')}</div>`,
        )
        .join('');
      renderSeatMore();
      $('seatHelp').textContent = `Biên bản sẽ in sơ đồ theo file "${F.name}" (${F.rows.length} hàng × ${F.cols} cột). Bấm "Bỏ file sơ đồ" để quay lại sơ đồ trang tự đánh số.`;
      return;
    }
    $('seatHelp').textContent = namedSubjects().length > 1 && seatRotateOn()
      ? 'Các hình trên là sơ đồ in trong biên bản của từng môn (bảng ở phía trên). Môn sau đổi kiểu đánh số (ngang ↔ dọc) cho dễ ghi số lên bàn.'
      : 'Hình trên là sơ đồ sẽ in trong biên bản (bảng ở phía trên)';
    renderSeatMore();
    const g = BB.seatGrid(nSeats(), seatMode());
    const subjNow = namedSubjects();
    $('seatPrev').innerHTML =
      (subjNow.length > 1 && seatRotateOn() ? `<b class="sp-title">Môn 1: ${esc(slotName(subjNow[0]).trim())}</b>` : '') +
      '<div class="sp-board">BẢNG</div>' +
      g.map(r => `<div class="sp-row">${r.map((v, c) => `<span class="${v ? '' : 'e'}${c === 2 ? ' gap' : ''}">${v || ''}</span>`).join('')}</div>`).join('');
  }
  $('seatMode').addEventListener('change', () => {
    store.set('seatMode', seatMode());
    renderSeatPlan();
    seatPreview();
    if (state.list) renderOut();
  });
  $('seats').addEventListener('input', seatPreview);
  $('seats').addEventListener('change', seatPreview);
  /* ---------- File sơ đồ chỗ ngồi có sẵn ---------- */
  async function loadSeatFile(f) {
    const msg = $('seatMsg');
    if (libsReady().length) {
      msg.innerHTML = alertHtml('err', 'Trang chưa tải xong.', '<p>Thầy cô đợi vài giây rồi chọn lại file.</p>');
      return;
    }
    try {
      const g = await BB.parseSeatFile(f.name, await readFile(f));
      state.seatFile = { name: f.name, rows: g.rows, cols: g.cols };
      store.set('seatFile', state.seatFile);
      msg.innerHTML = '';
      toast(`Đã đọc sơ đồ "${f.name}".`);
    } catch (err) {
      msg.innerHTML = errorHtml(err, 'Không đọc được file sơ đồ này.');
    }
    seatPreview();
    if (state.list) renderOut();
  }
  $('seatFile').addEventListener('change', e => {
    const f = e.target.files[0];
    e.target.value = '';
    if (f) loadSeatFile(f);
  });
  $('seatFileClear').addEventListener('click', () => {
    state.seatFile = null;
    store.set('seatFile', null);
    $('seatMsg').innerHTML = '';
    seatPreview();
    toast('Đã bỏ file sơ đồ, biên bản dùng sơ đồ trang tự đánh số.');
    if (state.list) renderOut();
  });
  /* ---------- Thư ký buổi thi (người ghi biên bản) và thư ký hội đồng thi ---------- */
  function tkHelp() {
    const dh = state.list ? listForWord().find(t => t.task === 'ĐH-GS')?.name || '' : state.ses?.dh[0] || '';
    $('tkHelp').textContent = state.tk
      ? `Biên bản ghi Người ghi biên bản: ${state.tk}. Xóa tên để chừa chỗ ghi tay.`
      : 'Gõ hoặc chọn tên; tên này in dưới chỗ ký Người ghi biên bản.';
    $('hdHelp').textContent = state.hd
      ? `Biên bản ghi Thư ký hội đồng thi: ${state.hd}. Xóa tên để ghi người điều hành.`
      : `Tên này in dưới chỗ ký Thư ký hội đồng thi; để trống thì ghi người điều hành${dh ? ' (' + dh + ')' : ''}.`;
  }
  function nameFromInput(id) {
    const raw = BB.norm($(id).value.normalize('NFC')).replace(/\s*\(.*\)$/, '');
    const inFile = state.data && state.data.teachers.find(t => keyOf(t.name) === keyOf(raw));
    return inFile ? inFile.name : raw;
  }
  $('tkInp').addEventListener('change', () => {
    const name = nameFromInput('tkInp');
    $('tkInp').value = name;
    if (name === state.tk) return;
    state.tk = name;
    if (state.ses) store.set(tkKeyOf(state.ses), name);
    tkHelp();
    toast(name ? `Người ghi biên bản: ${name}.` : 'Đã bỏ tên người ghi biên bản, biên bản chừa chỗ ghi tay.');
    if (state.list) renderOut();
  });
  $('hdInp').addEventListener('change', () => {
    const name = nameFromInput('hdInp');
    $('hdInp').value = name;
    if (name === state.hd) return;
    state.hd = name;
    if (state.ses) store.set(hdKeyOf(state.ses), name);
    store.set('hdLast', name);
    tkHelp();
    toast(name ? `Thư ký hội đồng thi: ${name}.` : 'Đã bỏ thư ký hội đồng thi, biên bản ghi người điều hành.');
    if (state.list) renderOut();
  });
  ['school', 'hall'].forEach(id => $(id).addEventListener('change', () => store.set(id, $(id).value)));
  [
    ['rooms', nRooms],
    ['seats', nSeats],
  ].forEach(([id, get]) =>
    $(id).addEventListener('change', () => {
      const v = get();
      $(id).value = v;
      store.set(id, String(v));
    }),
  );
  ['rooms', 'hall'].forEach(id =>
    $(id).addEventListener('change', () => {
      if (state.list) renderTable();
    }),
  );
  // Số phòng nhớ riêng từng buổi (khối 10, 11, 12 có số phòng khác nhau)
  $('rooms').addEventListener('change', () => {
    if (!state.ses) return;
    if (nRooms() === khoiRooms(state.ses)) store.del(roomsKeyOf(state.ses));
    else store.set(roomsKeyOf(state.ses), nRooms());
    prefillCa();
    if (state.list) renderCaPanel();
  });

  /* =========================================================
     Bước 5 – xuất biên bản
     ========================================================= */
  /* ---------- Sĩ số: mỗi phòng một ô ---------- */
  const sisoKeyOf = ses => 'siso_' + sessionKey(ses);
  const sisoKhoiKey = ses => 'sisoK_' + (ses && ses.khoi ? ses.khoi : '');
  function loadSiSo() {
    let m = state.ses ? store.get(sisoKeyOf(state.ses), null) : null;
    // Chưa nhập sĩ số cho buổi này: lấy theo danh sách số lượng học sinh từng phòng của khối
    const base = khoiPlan(state.ses);
    const planSizes = base ? expandRooms(base.phong) : null;
    if ((!m || typeof m !== 'object') && base) m = Object.fromEntries(Object.entries(planSizes).map(([p, n]) => [p, String(n)]));
    if (!m || typeof m !== 'object') m = state.ses ? store.get(sisoKhoiKey(state.ses), {}) : {};
    // Bản cũ khối 11 từng lưu 24 học sinh cho cả 25 phòng (tổng 600); tự thay bằng danh sách đúng 610.
    const staleKhoi11 = String(state.ses?.khoi) === '11' && planSizes && Object.keys(planSizes).length === 25 &&
      Object.keys(m || {}).length === 25 && Object.values(m || {}).every(v => String(v) === '24');
    if (staleKhoi11) m = Object.fromEntries(Object.entries(planSizes).map(([p, n]) => [p, String(n)]));
    state.siso = m && typeof m === 'object' ? m : {};
    if (staleKhoi11) saveSiSo();
    syncSeatsToPlan();
    renderSiSo();
  }
  // Số chỗ trên sơ đồ theo sĩ số lớn nhất của buổi (khối 11: 25, khối 10: 24).
  function syncSeatsToPlan() {
    const base = khoiPlan(state.ses);
    if (!base) return;
    const maxSize = Math.max(...Object.values(expandRooms(base.phong)));
    if (Number.isFinite(maxSize) && maxSize > 0) {
      $('seats').value = clampInt(maxSize, 4, 48, 24);
      store.set('seats', String($('seats').value));
      seatPreview();
    }
  }
  function saveSiSo() {
    if (!state.ses) return;
    store.set(sisoKeyOf(state.ses), state.siso);
    if (state.ses.khoi) store.set(sisoKhoiKey(state.ses), state.siso);
  }
  function siSo() {
    const out = {};
    const n = nRooms();
    Object.keys(state.siso || {}).forEach(k => {
      const v = String(state.siso[k] || '').trim();
      if (+k >= 1 && +k <= n && /^\d+$/.test(v)) out[+k] = v;
    });
    return out;
  }
  // Ghép các phòng liền nhau: P.3, P.4, P.5 -> P.3–P.5
  function ranges(list) {
    const out = [];
    for (let i = 0; i < list.length; i++) {
      let j = i;
      while (j + 1 < list.length && list[j + 1] === list[j] + 1) j++;
      out.push(j > i ? `P.${list[i]}–P.${list[j]}` : `P.${list[i]}`);
      i = j;
    }
    return out.join(', ');
  }
  function sisoCheck() {
    const el = $('sisoCheck');
    const n = nRooms();
    const m = siSo();
    const filled = Object.keys(m).length;
    const total = Object.values(m).reduce((t, v) => t + +v, 0);
    el.classList.remove('warn');
    renderRoomPlan();
    if (!filled) {
      el.textContent = 'Chưa nhập sĩ số phòng nào. Cột Sĩ số của Bảng 3 sẽ để trống để ghi tay.';
      return;
    }
    const miss = [];
    for (let i = 1; i <= n; i++) if (!m[i]) miss.push(i);
    el.textContent = `Đã nhập ${filled}/${n} phòng, tổng ${total} học sinh.` + (miss.length ? ` Phòng chưa nhập (sẽ để trống): ${ranges(miss)}.` : '');
    if (miss.length) el.classList.add('warn');
    document.querySelectorAll('#sisoGrid input[data-siso]').forEach(inp => inp.classList.toggle('empty', !m[+inp.dataset.siso]));
  }
  function renderSiSo() {
    const n = nRooms();
    let h = '';
    for (let i = 1; i <= n; i++) {
      const v = state.siso && state.siso[i] != null ? String(state.siso[i]) : '';
      h += `<div class="siso-cell"><span>P.${i}</span><input data-siso="${i}" value="${esc(v)}" inputmode="numeric" maxlength="3" autocomplete="off" aria-label="Sĩ số phòng ${i}"><input data-vroom="${i}" class="siso-vang" autocomplete="off" placeholder="SBD vắng" aria-label="Số báo danh học sinh vắng phòng ${i}"><small class="siso-cm" data-cm="${i}"></small></div>`;
    }
    $('sisoGrid').innerHTML = h;
    sisoCheck();
    renderSisoVang();
  }
  function fillSiSo(map) {
    state.siso = {};
    Object.keys(map).forEach(k => (state.siso[+k] = String(map[k])));
    saveSiSo();
    renderSiSo();
  }
  /* Dòng "SBD vắng" dưới mỗi ô sĩ số: cùng dữ liệu với mục "Học sinh vắng thi" ở bước 5 */
  function sisoVangMon() {
    const subjects = namedSubjects();
    return subjects.find(s => BB.subjectId(s) === state.sisoVangMon) || subjects[0];
  }
  function renderSisoVang() {
    const subjects = namedSubjects();
    const selected = sisoVangMon();
    const sel = $('sisoVangMon');
    sel.innerHTML = subjects.map(s => `<option value="${esc(BB.subjectId(s))}">${esc(slotName(s))}</option>`).join('');
    if (selected) sel.value = BB.subjectId(selected);
    $('sisoVangPick').hidden = subjects.length < 2;
    $('sisoVangNote').textContent = !selected
      ? 'Ô “SBD vắng” dùng được khi đã có tên môn thi.'
      : selected.ca
        ? `Đang nhập SBD vắng của ${slotName(selected)}. Sĩ số riêng của ca được nhập ở bước 4.`
        : partialPlan(selected)
          ? `Đang nhập SBD vắng của môn ${selected.name.trim()} (${partialPlan(selected).rooms.length} phòng: ${ranges(partialPlan(selected).rooms)}; sĩ số lấy theo danh sách môn này).`
          : `Đang nhập SBD vắng của môn ${selected.name.trim()}.`;
    const v = selected ? vangOf(selected) : {};
    const part = partialPlan(selected);
    const m = selected?.ca ? inspectCa(selected, state.list ? listForWord() : []).sizes : part ? part.sizes : siSo();
    document.querySelectorAll('#sisoGrid input[data-vroom]').forEach(inp => {
      const p = +inp.dataset.vroom;
      const list = v[p] || [];
      if (document.activeElement !== inp) inp.value = list.join(', ');
      inp.title = list.length ? `Vắng ${list.length}: ${list.join(', ')}` : '';
      inp.disabled = !selected || (selected.ca && caCell(selected, p).teacher === inactiveRoom) || (part && part.sizes[p] == null);
      inp.classList.toggle('has', list.length > 0);
      const cm = $('sisoGrid').querySelector(`[data-cm="${p}"]`);
      cm.textContent = list.length ? (m[p] ? `Có mặt ${Math.max(0, +m[p] - list.length)}` : `Vắng ${list.length}`) : '';
    });
  }
  function saveSisoVang(inp) {
    const mon = sisoVangMon();
    if (!mon) return;
    const p = +inp.dataset.vroom;
    const k = BB.subjectId(mon);
    const v = (state.vang[k] = state.vang[k] || {});
    const want = inp.value.normalize('NFC').split(/[,;\s]+/).map(x => x.trim()).filter(Boolean);
    const keep = [], dup = [];
    for (const sbd of want) {
      const up = sbd.toUpperCase();
      if (keep.some(x => x.toUpperCase() === up)) continue;
      const where = Object.keys(v).find(q => +q !== p && v[q].some(x => x.toUpperCase() === up));
      if (where) dup.push(`${sbd} (đã có ở P.${where})`);
      else keep.push(sbd);
    }
    const before = (v[p] || []).join(',');
    v[p] = keep;
    saveVang();
    inp.value = keep.join(', ');
    if (dup.length) toast(`Không thêm số báo danh trùng: ${dup.join(', ')}.`, 'warn');
    else if (before !== keep.join(',')) toast(keep.length ? `Đã lưu ${keep.length} học sinh vắng ở P.${p} · ${slotName(mon)}.` : `Đã xóa học sinh vắng ở P.${p} · ${slotName(mon)}.`);
    if (state.list) renderOut();
    else renderSisoVang();
  }
  $('sisoVangMon').addEventListener('change', e => {
    state.sisoVangMon = e.target.value;
    renderSisoVang();
  });
  $('sisoGrid').addEventListener('change', e => {
    const inp = e.target.closest('input[data-vroom]');
    if (inp) saveSisoVang(inp);
  });
  $('sisoGrid').addEventListener('focusout', e => {
    if (e.target.closest('input[data-vroom]')) setTimeout(renderSisoVang, 0);
  });

  $('sisoGrid').addEventListener('input', e => {
    const inp = e.target.closest('input[data-siso]');
    if (!inp) return;
    const v = inp.value.replace(/\D/g, '').slice(0, 3);
    if (v !== inp.value) inp.value = v;
    if (v) state.siso[+inp.dataset.siso] = v;
    else delete state.siso[+inp.dataset.siso];
    saveSiSo();
    sisoCheck();
    renderSisoVang();
  });
  $('sisoGrid').addEventListener('keydown', e => {
    const inp = e.target.closest('input[data-siso], input[data-vroom]');
    if (!inp || e.key !== 'Enter') return;
    e.preventDefault();
    const next = inp.dataset.vroom
      ? $('sisoGrid').querySelector(`input[data-vroom="${+inp.dataset.vroom + 1}"]`)
      : $('sisoGrid').querySelector(`input[data-siso="${+inp.dataset.siso + 1}"]`);
    if (inp.dataset.vroom && !next) inp.blur();
    if (next) {
      next.focus();
      next.select();
    }
  });
  // Dán cả dãy số (từ Excel hoặc "P.1: 24 …") vào một ô: trang chia ra các phòng, bắt đầu từ ô đang dán
  $('sisoGrid').addEventListener('paste', e => {
    const inp = e.target.closest('input[data-siso]');
    if (!inp) return;
    const text = (e.clipboardData || window.clipboardData).getData('text');
    if (!text || (text.match(/\d+/g) || []).length < 2) return;
    e.preventDefault();
    const parsed = BB.parseSiSo(text, 0);
    const labeled = /p(h[oòóỏõọ]ng)?\s*\.?\s*\d/i.test(text);
    const start = +inp.dataset.siso;
    const vals = Object.keys(parsed)
      .map(Number)
      .sort((a, b) => a - b);
    vals.forEach(k => {
      const room = labeled ? k : start + k - 1;
      if (room >= 1 && room <= nRooms()) state.siso[room] = String(+parsed[k]);
    });
    saveSiSo();
    renderSiSo();
    toast(`Đã dán sĩ số cho ${vals.length} phòng. Thầy cô xem lại từng ô.`);
  });
  $('rooms').addEventListener('change', renderSiSo);
  $('sisoAllBtn').addEventListener('click', () => {
    const v = ($('sisoAllVal').value || '').replace(/\D/g, '').slice(0, 3) || String(nSeats());
    $('sisoAllVal').value = v;
    const map = {};
    for (let i = 1; i <= nRooms(); i++) map[i] = v;
    fillSiSo(map);
    $('rosterMsg').innerHTML = '';
    toast(`Đã điền sĩ số ${v} cho cả ${nRooms()} phòng. Phòng nào khác thì sửa riêng ô đó.`);
  });
  $('sisoAllVal').addEventListener('keydown', e => {
    if (e.key === 'Enter') {
      e.preventDefault();
      $('sisoAllBtn').click();
    }
  });
  $('sisoClear').addEventListener('click', () => {
    fillSiSo({});
    $('rosterMsg').innerHTML = '';
    toast('Đã xóa sĩ số các phòng.');
  });
  let rosterRequest = 0;
  $('rosterFile').addEventListener('change', async e => {
    const f = e.target.files[0];
    e.target.value = '';
    if (!f) return;
    const request = ++rosterRequest;
    const session = state.ses;
    const msg = $('rosterMsg');
    if (libsReady().length) {
      msg.innerHTML = alertHtml('err', 'Trang chưa tải xong.', '<p>Thầy cô đợi vài giây rồi chọn lại file.</p>');
      return;
    }
    try {
      checkExcelFile(f);
      const bytes = await readFile(f);
      if (request !== rosterRequest || session !== state.ses) return;
      const res = BB.parseRoster(bytes);
      const map = {};
      res.rooms.forEach(r => (map[r.p] = String(r.n)));
      fillSiSo(map);
      const n = nRooms();
      const notes = [];
      if (res.byOrder) notes.push('Tên phòng trong file không có số rõ ràng nên trang đánh P.1, P.2… theo thứ tự xuất hiện trong file.');
      if (res.rooms.length !== n) notes.push(`File có ${res.rooms.length} phòng, còn ô Số phòng thi đang là ${n}. Thầy cô kiểm tra lại số phòng.`);
      msg.innerHTML = alertHtml(
        notes.length ? 'warn' : 'ok',
        `Đã đếm sĩ số ${res.rooms.length} phòng, tổng ${res.total} học sinh`,
        `<p>${esc(f.name)}</p>` + notes.map(x => `<p>${esc(x)}</p>`).join(''),
      );
    } catch (err) {
      if (request === rosterRequest && session === state.ses) msg.innerHTML = errorHtml(err, 'Không đọc được file danh sách thí sinh.');
    }
  });
  // Danh sách đưa vào biên bản: ai có người gác thay thì ghi tên người gác, kèm "(thay …)"
  function listForWord() {
    return state.list.map(t => {
      const th = state.thay[t.name];
      return th ? { ...t, name: th.name, to: th.to, orig: t.name } : t;
    });
  }

  function buildCtx() {
    const s = state.ses;
    const list = listForWord();
    return {
      school: $('school').value.trim() || 'Trường THPT',
      ky: $('ky').value.trim(),
      buoi: s.buoi,
      thu: s.thu || (s.date ? BB.DAYS[s.date.getDay()] : ''),
      dateShort: s.date ? BB.fmtShort(s.date) : '',
      dateLong: s.date ? BB.fmtLong(s.date) : '',
      khoi: s.khoi,
      dh: list.find(t => t.task === 'ĐH-GS')?.name || '',
      list,
      rooms: nRooms(),
      seats: nSeats(),
      seatMode: seatMode(),
      seatFile: state.seatFile,
      tk: state.tk || '',
      hd: state.hd || '',
      vang: state.vang,
      siSo: siSo(),
      hshn: hsOfSession(),
    };
  }

  function renderOut() {
    if (state.list) renderThuBai();
    const subj = namedSubjects();
    const nHs = hsOfSession().length;
    const parts = 'Bảng 1, ' + (state.seatFile ? 'sơ đồ theo file' : 'sơ đồ chỗ ngồi') + ', Bảng 2, Bảng 3' + (nHs ? `, danh sách ${nHs} HS hòa nhập` : '');
    renderVang();
    renderHv();
    $('outList').innerHTML = subj.length
      ? subj
          .map(
            (s, i) => `<div class="out"><b>${esc(slotName(s).trim().toUpperCase())}</b><small>${esc(s.time.trim() || 'Chưa nhập giờ làm bài')}${roomCountText(s)}<br>${esc(parts)}${!state.seatFile && subj.length > 1 && seatRotateOn() ? esc(` (đánh số ${SEAT_LABEL[seatModeFor(s)]})`) : ''}${s.ca ? ', theo kết quả bốc thăm' : commonSubjects().indexOf(s) > 0 && hvActive() ? ', giám thị đổi phòng' : ''}${vangCount(s) ? esc(`, ${vangCount(s)} HS vắng`) : ''}</small>
      <div class="out-btns"><button type="button" class="btn btn-primary" data-out="${i}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 4v11m0 0-4-4m4 4 4-4M5 19h14"/></svg>Tải file Word</button>
      <button type="button" class="btn btn-ghost" data-tv="${i}">📺 Chiếu lên tivi</button></div></div>`,
          )
          .join('')
      : '<p class="empty">Chưa có môn thi. Thầy cô nhập môn ở bước 3.</p>';
    $('zipBtn').disabled = subj.length < 2 || $('zipBtn').classList.contains('busy');
    $('zipBtn').title = subj.length < 2 ? 'Cần ít nhất 2 môn để tải chung một file .zip' : '';
  }

  function roomCountText(s) {
    if (s.ca) {
      const n = state.list ? inspectCa(s).active : 0;
      return n ? ` · ${n} phòng` : '';
    }
    const plan = partialPlan(s);
    return ` · ${plan ? plan.rooms.length : nRooms()} phòng`;
  }

  /* ---------- Học sinh vắng thi (in vào cột "SBD học sinh vắng" của Bảng 3) ---------- */
  const vangOf = subject => state.vang[BB.subjectId(subject)] || {};
  const vangCount = subject => Object.values(vangOf(subject)).reduce((n, a) => n + a.length, 0);
  function saveVang() {
    for (const k of Object.keys(state.vang)) {
      for (const p of Object.keys(state.vang[k])) if (!state.vang[k][p].length) delete state.vang[k][p];
      if (!Object.keys(state.vang[k]).length) delete state.vang[k];
    }
    if (state.ses) store.set(vangKeyOf(state.ses), state.vang);
  }
  function renderVang() {
    renderSisoVang();
    const subj = namedSubjects();
    $('vangBox').hidden = !subj.length;
    if (!subj.length) return;
    const commonRooms = (state.list || []).filter(t => /^P\.\d+$/.test(t.task)).map(t => +t.task.slice(2)).sort((a, b) => a - b);
    const blocks = subj
      .map(s => {
        const v = vangOf(s);
        const rooms = s.ca ? [...inspectCa(s).rooms.keys()] : partialPlan(s) ? commonRooms.filter(p => partialPlan(s).sizes[p] != null) : commonRooms;
        const ps = Object.keys(v).map(Number).sort((a, b) => a - b);
        if (!ps.length) return '';
        const rows = ps
          .map(p => {
            const miss = !rooms.includes(p) ? ' <em>(phòng này không có trong phân công, sẽ không in)</em>' : '';
            const chips = v[p]
              .map(sbd => `<span class="vang-chip">${esc(sbd)}<button type="button" data-vang-del="${esc(BB.subjectId(s))}|${p}|${esc(sbd)}" aria-label="Xóa số báo danh ${esc(sbd)} ở phòng ${p}">×</button></span>`)
              .join('');
            return `<div class="vang-row"><span class="vang-p">P.${p}</span><span class="vang-chips">${chips}</span>${miss}</div>`;
          })
          .join('');
        return `<div class="vang-subj"><b>${esc(slotName(s).trim().toUpperCase())}</b> <small>${vangCount(s)} học sinh vắng</small>${rows}</div>`;
      })
      .join('');
    $('vangList').innerHTML = blocks || '<p class="help">Chưa nhập học sinh vắng nào. Nếu có học sinh vắng, bấm nút trên để gõ số báo danh ở bảng sĩ số.</p>';
  }
  // Về chỗ nhập SBD vắng duy nhất: bảng sĩ số trong mục "Thông tin in trên biên bản"
  $('vangGo').addEventListener('click', () => {
    $('infoBox').open = true;
    const first = $('sisoGrid').querySelector('input[data-vroom]');
    $('sisoVangBar').scrollIntoView({ behavior: 'smooth', block: 'start' });
    if (first && !first.disabled) setTimeout(() => first.focus({ preventScroll: true }), 400);
  });
  $('vangList').addEventListener('click', e => {
    const b = e.target.closest('[data-vang-del]');
    if (!b) return;
    const [key, p, sbd] = b.dataset.vangDel.split('|');
    const v = state.vang[key] || {};
    if (v[p]) v[p] = v[p].filter(x => x !== sbd);
    saveVang();
    toast(`Đã xóa số báo danh ${sbd} ở P.${p}.`);
    renderOut();
  });

  function download(filename, blob) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.rel = 'noopener';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }
  /* Kiểm đếm bài thi: giáo viên coi phòng mang bài xuống phòng điều hành, giáo viên văn phòng kiểm đếm trước khi niêm phong.
     Chia các phòng thi của môn cho người làm văn phòng thành từng đoạn liền nhau, số phòng mỗi người chênh nhau tối đa 1. */
  function splitCount(rooms, people) {
    const n = people.length,
      out = new Map();
    if (!n || !rooms.length) return out;
    const base = Math.floor(rooms.length / n),
      extra = rooms.length % n;
    let at = 0;
    people.forEach((t, i) => {
      const k = base + (i < extra ? 1 : 0);
      const part = rooms.slice(at, at + k);
      at += k;
      if (!part.length) return;
      const contiguous = part[part.length - 1] - part[0] === part.length - 1;
      out.set(t, part.length === 1 ? 'P.' + part[0] : contiguous ? `P.${part[0]}–${part[part.length - 1]}` : ranges(part));
    });
    return out;
  }
  // Người kiểm đếm là người được phân công Văn phòng của buổi (không tính giám thị chỉ rảnh ở một môn/ca)
  /* Thầy cô sửa tay: { môn: { bo: [tên], tay: { tên: 'P.1–3' } } }.
     Người bị bỏ không kiểm đếm; người sửa tay giữ đúng phòng đã ghi; phòng còn lại chia đều cho những người còn lại. */
  const kiemDemKeyOf = ses => 'kiemDem_' + sessionKey(ses);
  const kdOf = subject => {
    const all = (state.kiemDem ||= {});
    const k = BB.subjectId(subject);
    const kd = (all[k] ||= { bo: [], tay: {} });
    kd.them ||= [];
    return kd;
  };
  function parseRooms(text) {
    const out = [];
    String(text || '').split(/[,;]+/).forEach(part => {
      const n = (part.match(/\d+/g) || []).map(Number);
      if (n.length >= 2 && /[-–→>]|đến/.test(part)) for (let i = Math.min(n[0], n[1]); i <= Math.max(n[0], n[1]); i++) out.push(i);
      else out.push(...n);
    });
    return [...new Set(out)].sort((a, b) => a - b);
  }
  const roomText = part => {
    if (!part.length) return '';
    const contiguous = part[part.length - 1] - part[0] === part.length - 1;
    return part.length === 1 ? 'P.' + part[0] : contiguous ? `P.${part[0]}–${part[part.length - 1]}` : ranges(part);
  };
  function withThuBai(ctx, vpNames, subject) {
    const rooms = [...new Set(ctx.list.filter(t => /^P\.\d+$/.test(t.task)).map(t => +t.task.slice(2)))].sort((a, b) => a - b);
    const kd = subject ? kdOf(subject) : { bo: [], tay: {}, them: [] };
    // Người làm văn phòng, cộng thêm người thầy cô bổ sung (giám thị hành lang, coi phòng xong… đều được)
    const them = new Set(kd.them || []);
    const vp = BB.ordered(ctx.list).filter(t => (t.task === 'Văn phòng' && vpNames.has(keyOf(t.name))) || them.has(keyOf(t.name)));
    const bo = new Set(kd.bo);
    const share = new Map();
    const taken = new Set();
    for (const t of vp) {
      const k = keyOf(t.name);
      if (bo.has(k) || kd.tay[k] == null) continue;
      const mine = parseRooms(kd.tay[k]).filter(p => rooms.includes(p));
      mine.forEach(p => taken.add(p));
      share.set(t, roomText(mine) || '—');
    }
    const auto = vp.filter(t => !bo.has(keyOf(t.name)) && !share.has(t));
    splitCount(rooms.filter(p => !taken.has(p)), auto).forEach((v, t) => share.set(t, v));
    const free = rooms.filter(p => !taken.has(p) && !auto.length);
    return {
      ...ctx,
      kiemDemThieu: free,
      kiemDemBo: vp.filter(t => bo.has(keyOf(t.name))),
      list: ctx.list.map(t => (share.has(t) ? { ...t, thuBai: share.get(t) } : t)),
    };
  }
  function exportContext(ctx, subject, common, rotate) {
    const vpNames = new Set(ctx.list.filter(t => t.task === 'Văn phòng').map(t => keyOf(t.name)));
    return withThuBai(exportContextBase(ctx, subject, common, rotate), vpNames, subject);
  }
  function exportContextBase(ctx, subject, common, rotate) {
    ctx = { ...ctx, hnRooms: hnRoomsOf(subject), seatMode: seatModeFor(subject) };
    if (subject.ca) {
      const status = inspectCa(subject, ctx.list);
      // Ca chỉ dùng một phần các phòng (ví dụ Hóa học khối 11: P.15–P.25): tiêu đề Bảng 1 ghi đúng khoảng phòng
      const active = Object.keys(status.sizes || {}).map(Number).filter(p => caCell(subject, p).teacher !== inactiveRoom);
      const plan = roomPlan(state.ses, subject);
      const span = plan ? plan.rooms : active;
      return {
        ...ctx,
        ...(span.length ? { roomFrom: Math.min(...span), rooms: Math.max(...span) } : {}),
        siSo: status.sizes,
        list: ctx.list.map(t => {
          if (!canInvigilate(t)) return t;
          const room = status.teacherRooms.get(keyOf(t.orig || t.name));
          return { ...t, task: room ? 'P.' + room : 'Văn phòng' };
        }),
      };
    }
    const index = common.indexOf(subject);
    const out = rotate && index > 0 ? { ...ctx, list: BB.rotateRooms(ctx.list, index, common.length) } : ctx;
    // Môn chỉ thi ở một phần các phòng (ví dụ Tiếng Anh khối 12: P.1–P.18): giám thị các phòng còn lại về văn phòng
    const plan = partialPlan(subject);
    if (!plan) return out;
    const inPlan = new Set(plan.rooms);
    return {
      ...out,
      rooms: Math.max(...plan.rooms),
      roomFrom: Math.min(...plan.rooms),
      siSo: Object.fromEntries(plan.rooms.map(p => [p, String(plan.sizes[p])])),
      list: out.list.map(t => (/^P\.\d+$/.test(t.task) && !inPlan.has(+t.task.slice(2)) ? { ...t, task: 'Văn phòng' } : t)),
    };
  }

  function checkCaBeforeExport(subjects) {
    for (const subject of subjects.filter(s => s.ca)) {
      const problems = caProblems(subject);
      if (!problems.length) continue;
      goToStep(4);
      const status = inspectCa(subject);
      const room = status.invalid[0] || status.missing[0];
      if (room) $('caGrid').querySelector(`input[data-ca="${subject.ca}"][data-room="${room}"]`)?.focus({ preventScroll: true });
      toast(`${subject.label}: ${problems[0]}. Kiểm tra bảng bốc thăm trước khi xuất.`, 'err');
      return false;
    }
    return true;
  }

  function beforeExport(subjects, selected = subjects) {
    if (!state.list || !checkSubjects(subjects) || !checkCaNames()) {
      goToStep(3);
      return false;
    }
    const miss = libsReady();
    if (miss.length) {
      toast('Trang chưa tải xong thư viện ' + miss.join(', ') + '. Thầy cô tải lại trang (F5).', 'err');
      return false;
    }
    if (!checkCaBeforeExport(selected)) return false;
    if (selected.some(s => !s.ca) && renderStats().length) toast('Phân công môn chung còn chỗ cần kiểm tra ở bước 4. File vẫn được tạo.');
    return true;
  }
  function exportDone(text) {
    $('dlMsg').innerHTML = alertHtml('ok', text, '<p>File nằm trong thư mục Tải về (Downloads) của máy. Nếu không thấy, thầy cô kiểm tra trình duyệt có chặn tải file không.</p>');
  }
  function exportFail(err) {
    console.error(err);
    $('dlMsg').innerHTML = alertHtml('err', 'Chưa tạo được file Word.', '<p>Thầy cô thử lại. Nếu vẫn lỗi, tải lại trang (F5) rồi làm lại từ bước 1.</p>');
  }

  $('outList').addEventListener('click', async e => {
    const b = e.target.closest('[data-out]');
    const subjects = namedSubjects();
    if (!b) return;
    const s = subjects[+b.dataset.out];
    if (!s || !beforeExport(subjects, [s])) return;
    setBusy(b, true);
    try {
      const ctx = buildCtx();
      const name = BB.fileName(ctx, s);
      const doc = BB.buildDoc(exportContext(ctx, s, commonSubjects(), hvIsOn()), s);
      download(name, await docx.Packer.toBlob(doc));
      exportDone('Đã tạo file ' + name);
    } catch (err) {
      exportFail(err);
    } finally {
      setBusy(b, false);
    }
  });

  $('zipBtn').addEventListener('click', async () => {
    const b = $('zipBtn');
    const subjects = namedSubjects();
    if (subjects.length < 2 || !beforeExport(subjects)) return;
    const rotate = hvIsOn();
    setBusy(b, true, 'Đang nén…');
    try {
      const ctx = buildCtx();
      const z = new JSZip();
      const used = new Set();
      const common = commonSubjects();
      const contexts = subjects.map(subject => exportContext(ctx, subject, common, rotate));
      const slots = caSubjects();
      const handover = slots.length === 2 ? BB.buildHandover(ctx, slots, caMovement()) : null;
      for (const [index, subject] of subjects.entries()) {
        const base = BB.fileName(ctx, subject).slice(0, -5);
        let name = base + '.docx';
        for (let suffix = 2; used.has(name.toLowerCase()); suffix++) name = `${base} (${suffix}).docx`;
        used.add(name.toLowerCase());
        z.file(name, await docx.Packer.toBlob(BB.buildDoc(contexts[index], subject)));
      }
      if (handover) z.file(BB.handoverName(ctx), await docx.Packer.toBlob(handover));
      const name = BB.zipName(ctx);
      download(name, await z.generateAsync({ type: 'blob' }));
      exportDone(`Đã tạo file ${name} (${subjects.length} môn/ca${handover ? ' và bảng điều động' : ''})`);
    } catch (err) {
      exportFail(err);
    } finally {
      setBusy(b, false);
      b.disabled = namedSubjects().length < 2;
    }
  });

  /* ---------- Chiếu lên tivi: Bảng 1 và sơ đồ chỗ ngồi hiện ngay trên trang (không cần xuất Word) ---------- */
  const tv = { i: 0, page: 0 };
  function tvContext(subject) {
    return exportContext(buildCtx(), subject, commonSubjects(), hvIsOn());
  }
  function tvInfo(ctx, s) {
    return `<div class="tv-info"><span><b>Buổi:</b> ${esc(ctx.buoi)} – ${esc(ctx.thu)}, ${esc(ctx.dateShort)}${ctx.khoi ? ' – Khối ' + esc(ctx.khoi) : ''}</span>
      <span><b>Môn kiểm tra:</b> <span class="mon">${esc(slotName(s).trim().toUpperCase())}</span> ${s.time ? '(' + esc(s.time.trim()) + ')' : ''}</span></div>`;
  }
  function tvTable(ctx) {
    const GN = ['I. ĐIỀU HÀNH – TRỰC ĐỀ', `II. COI KIỂM TRA TẠI PHÒNG (P.${ctx.roomFrom || 1} – P.${ctx.rooms})`, 'III. GIÁM SÁT HÀNH LANG – VĂN PHÒNG – KHÁC'];
    const HN = ctx.hnRooms || {};
    const items = [];
    let last = -1;
    BB.ordered(ctx.list).forEach((x, i) => {
      const g = BB.groupOf(x.task);
      if (g !== last) {
        items.push({ group: GN[g] });
        last = g;
      }
      const hn = /^P\.\d+$/.test(x.task) && HN[x.task.slice(2)];
      items.push({ stt: i + 1, name: x.name, orig: x.orig, to: x.to, task: x.task, hn: hn ? hn.short : '', thu: x.thuBai || '' });
    });
    // chia đôi theo số dòng (dòng có "(thay …)" tính gần 2 dòng)
    const w = it => (it.orig ? 1.7 : 1);
    const total = items.reduce((t, it) => t + w(it), 0);
    let acc = 0, cut = items.length;
    for (let k = 0; k < items.length; k++) {
      if (acc >= total / 2 && !items[k - 1]?.group) {
        cut = k;
        break;
      }
      acc += w(items[k]);
    }
    const halves = [items.slice(0, cut), items.slice(cut)];
    if (halves[1].length && !halves[1][0].group) {
      const g = [...halves[0]].reverse().find(it => it.group);
      if (g) halves[1].unshift({ group: g.group + ' (tiếp)' });
    }
    const lines = Math.max(...halves.map(h => h.reduce((t, it) => t + w(it), 0)), 1) + 1;
    const fs = Math.max(1.1, Math.min(2.6, 74 / lines));
    const table = arr => `<table><thead><tr><th>STT</th><th>Họ và tên giáo viên</th><th>Tổ</th><th>Nhiệm vụ</th><th>Kiểm đếm bài</th><th>Ghi chú</th></tr></thead><tbody>${arr.map(it =>
      it.group ? `<tr class="grp"><td colspan="6">${esc(it.group)}</td></tr>`
        : `<tr><td class="c">${it.stt}</td><td>${esc(it.name)}${it.orig ? `<small>(thay ${esc(it.orig)})</small>` : ''}</td><td class="c">${esc(it.to || '')}</td>
          <td class="task${it.hn ? ' hn' : ''}">${esc(it.task)}</td><td class="task thu">${esc(it.thu)}</td><td class="hn-note">${esc(it.hn)}</td></tr>`).join('')}</tbody></table>`;
    return `<div class="tv-cols" style="--tv-fs:${fs.toFixed(2)}vh">${halves.map(table).join('')}</div>`;
  }
  function tvSeat(ctx) {
    let grid;
    if (ctx.seatFile) {
      grid = `<div class="tv-grid" style="grid-template-columns:repeat(${ctx.seatFile.cols},auto)">${ctx.seatFile.rows.map(r => r.map(c =>
        `<span class="f${c.t ? '' : ' e'}" style="grid-column:span ${c.span || 1}">${esc(c.t)}</span>`).join('')).join('')}</div>`;
      return `<div class="tv-seat"><h2>SƠ ĐỒ ĐÁNH SỐ BÁO DANH – CHỖ NGỒI THÍ SINH</h2>${grid}<p>Sơ đồ theo file giáo viên điều hành tải lên.</p></div>`;
    }
    const g = BB.seatGrid(ctx.seats, ctx.seatMode);
    grid = `<div class="tv-grid" style="grid-template-columns:repeat(4,auto)">${g.map(r => r.map((v, c) =>
      `<span class="${v ? '' : 'e'}${c === 2 ? ' gap' : ''}">${v || ''}</span>`).join('')).join('')}</div>`;
    return `<div class="tv-seat"><h2>SƠ ĐỒ ĐÁNH SỐ BÁO DANH – CHỖ NGỒI THÍ SINH</h2><div class="tv-board">BẢNG</div>${grid}
      <p><b>Cách đánh số:</b> ${esc(BB.seatText(ctx.seats, ctx.seatMode))}</p></div>`;
  }
  function renderTv() {
    const subjects = namedSubjects();
    const s = subjects[tv.i];
    if (!s) return closeTv();
    const ctx = tvContext(s);
    $('tvSubj').innerHTML = subjects.map((x, i) => `<option value="${i}">${esc(slotName(x).trim())}</option>`).join('');
    $('tvSubj').value = String(tv.i);
    document.querySelectorAll('[data-tv-page]').forEach(b => b.classList.toggle('on', +b.dataset.tvPage === tv.page));
    $('tvPage').innerHTML = tv.page === 0
      ? `<div class="tv-head"><b>${esc(ctx.school.toUpperCase())}</b><h2>BẢNG PHÂN CÔNG VÀ TÌNH HÌNH GIÁO VIÊN COI KIỂM TRA</h2>
         <div class="tv-sub">KIỂM TRA ${esc(ctx.ky.toUpperCase())}</div></div>${tvInfo(ctx, s)}${tvTable(ctx)}`
      : `${tvInfo(ctx, s)}${tvSeat(ctx)}`;
    // thu nhỏ chữ cho Bảng 1 vừa khít một màn hình
    const cols = $('tvPage').querySelector('.tv-cols');
    if (cols) {
      let fs = 2.6;
      cols.style.setProperty('--tv-fs', fs + 'vh');
      while (fs > 0.9 && [...cols.children].some(t => t.offsetHeight > cols.clientHeight)) {
        fs -= 0.05;
        cols.style.setProperty('--tv-fs', fs.toFixed(2) + 'vh');
      }
    }
  }
  function openTv(i) {
    const subjects = namedSubjects();
    if (!subjects[i] || !beforeExport(subjects, [subjects[i]])) return;
    tv.i = i;
    tv.page = 0;
    $('tv').hidden = false;
    document.body.classList.add('has-box-full');
    renderTv();
    const el = $('tv');
    const req = el.requestFullscreen || el.webkitRequestFullscreen;
    if (req) Promise.resolve(req.call(el)).catch(() => {});
  }
  function closeTv() {
    $('tv').hidden = true;
    document.body.classList.toggle('has-box-full', !!document.querySelector('.box-full'));
    const d = document;
    if (d.fullscreenElement === $('tv') || d.webkitFullscreenElement === $('tv')) (d.exitFullscreen || d.webkitExitFullscreen).call(d);
  }
  $('outList').addEventListener('click', e => {
    const b = e.target.closest('[data-tv]');
    if (b) openTv(+b.dataset.tv);
  });
  $('tvSubj').addEventListener('change', e => {
    tv.i = +e.target.value;
    renderTv();
  });
  document.querySelectorAll('[data-tv-page]').forEach(b => b.addEventListener('click', () => {
    tv.page = +b.dataset.tvPage;
    renderTv();
  }));
  $('tvClose').addEventListener('click', closeTv);
  $('tvFull').addEventListener('click', () => {
    const el = $('tv');
    const req = el.requestFullscreen || el.webkitRequestFullscreen;
    if (req) Promise.resolve(req.call(el)).catch(() => toast('Trình duyệt chưa cho toàn màn hình. Thầy cô bấm phím F11.'));
  });
  document.addEventListener('keydown', e => {
    if ($('tv').hidden) return;
    if (e.key === 'Escape' && !document.fullscreenElement) closeTv();
    else if (e.key === 'ArrowRight' || e.key === 'PageDown') {
      if (tv.page === 0) tv.page = 1;
      else if (tv.i < namedSubjects().length - 1) {
        tv.i++;
        tv.page = 0;
      }
      renderTv();
    } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
      if (tv.page === 1) tv.page = 0;
      else if (tv.i > 0) {
        tv.i--;
        tv.page = 1;
      }
      renderTv();
    }
  });
  window.addEventListener('resize', () => {
    if (!$('tv').hidden) renderTv();
  });

  /* ---------- Xem toàn màn hình ---------- */
  (() => {
    const btn = $('fsBtn');
    const d = document;
    const el = d.documentElement;
    const req = el.requestFullscreen || el.webkitRequestFullscreen;
    const exit = d.exitFullscreen || d.webkitExitFullscreen;
    const enabled = d.fullscreenEnabled || d.webkitFullscreenEnabled;
    if (!req || !exit || !enabled) return; // trình duyệt không hỗ trợ (ví dụ Safari trên iPhone): ẩn nút
    btn.hidden = false;
    const isFs = () => !!(d.fullscreenElement || d.webkitFullscreenElement);
    const sync = () => {
      const on = isFs();
      const label = on ? 'Thoát toàn màn hình' : 'Xem toàn màn hình';
      btn.setAttribute('aria-label', label);
      btn.title = label + (on ? ' (hoặc bấm Esc)' : '');
      btn.classList.toggle('is-on', on);
      btn.setAttribute('aria-pressed', on ? 'true' : 'false');
    };
    btn.addEventListener('click', () => {
      try {
        const r = isFs() ? exit.call(d) : req.call(el);
        if (r && r.catch) r.catch(() => toast('Trình duyệt chưa cho xem toàn màn hình. Thầy cô có thể bấm phím F11.'));
      } catch (e) {
        toast('Trình duyệt chưa cho xem toàn màn hình. Thầy cô có thể bấm phím F11.');
      }
    });
    d.addEventListener('fullscreenchange', sync);
    d.addEventListener('webkitfullscreenchange', sync);
    sync();
  })();

  /* ---------- Phóng to mục gác thay, mục hành lang – văn phòng ra toàn màn hình (Esc hoặc bấm lại để thu nhỏ) ---------- */
  function setBoxFull(box, on) {
    const btn = box.querySelector('.box-full-btn');
    box.classList.toggle('box-full', on);
    document.body.classList.toggle('has-box-full', !!document.querySelector('.box-full'));
    if (on && box.tagName === 'DETAILS') box.open = true;
    btn.setAttribute('aria-pressed', String(on));
    btn.textContent = on ? '✕ Thu nhỏ (Esc)' : '⛶ Phóng to toàn màn hình';
    if (on) box.scrollTop = 0;
    else box.scrollIntoView({ block: 'start' });
  }
  document.querySelectorAll('.box-full-btn').forEach(btn =>
    btn.addEventListener('click', () => {
      const box = btn.closest('details, section.step');
      setBoxFull(box, !box.classList.contains('box-full'));
    }),
  );
  document.addEventListener('keydown', e => {
    const open = document.querySelectorAll('.box-full');
    if (e.key === 'Escape' && open.length) setBoxFull(open[open.length - 1], false);
  });

  /* ---------- Giao diện sáng / tối, xóa dữ liệu đã nhớ ---------- */
  $('themeBtn').addEventListener('click', () => {
    const root = document.documentElement;
    const dark = root.dataset.theme ? root.dataset.theme === 'dark' : window.matchMedia('(prefers-color-scheme: dark)').matches;
    root.dataset.theme = dark ? 'light' : 'dark';
    store.set('theme', root.dataset.theme);
  });
  $('resetBtn').addEventListener('click', () => {
    if (!confirm('Xóa tên trường, vị trí hành lang, số phòng, môn thi và file học sinh hòa nhập đã nhớ trên trình duyệt này?')) return;
    store.clear();
    location.reload();
  });

  /* ---------- Khởi động ---------- */
  restoreSettings();
  step(1);
  const miss = libsReady();
  if (miss.length) {
    $('libErr').innerHTML = `${ICON_WARN}<div><b>Trang chưa tải đủ thành phần (${esc(miss.join(', '))}).</b><p>Thầy cô kiểm tra mạng rồi tải lại trang (F5).</p></div>`;
    $('libErr').hidden = false;
  } else {
    restoreHs();
    hsPull();
    loadBuiltin(true);
  }
})();
